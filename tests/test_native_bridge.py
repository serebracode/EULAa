"""Executes compiled Swift protocol locally. Does not open Word or a UI window."""
from pathlib import Path
import subprocess,tempfile,unittest
ROOT=Path(__file__).resolve().parents[1]
BINARY=ROOT/'release/native/License Builder UI.app/Contents/MacOS/LicenseBuilderUI'
def enc(s): return ''.join(f'{int.from_bytes(s.encode("utf-16-le")[i:i+2],"little"):04X}' for i in range(0,len(s.encode('utf-16-le')),2))
def dec(s): return bytes.fromhex(''.join(s[i+2:i+4]+s[i:i+2] for i in range(0,len(s),4))).decode('utf-16-le')
def request(value='ООО «Тест»'):
 return '\n'.join(['LB1','N\tsession-1','B\t'+enc('NUMBER,LICENSEE'),'V\t0','M\t'+enc('Сообщение'),'S\t'+enc('Не настроен'),'F\tNUMBER\t'+enc('Номер')+'\t'+enc('031226'),'F\tLICENSEE\t'+enc('Лицензиат')+'\t'+enc(value),'F\tDOMAIN\t'+enc('Домен')+'\t'+enc('example.test'),'T\tweb\t'+enc('Веб')+'\t1\t0\t'+enc('DOMAIN')])
class NativeBridgeTests(unittest.TestCase):
 def run_protocol(self,text):
  with tempfile.TemporaryDirectory() as d:
   p=Path(d)/'request';p.write_text(text,encoding='utf-8')
   return subprocess.run([str(BINARY),str(p),'--validate'],capture_output=True,text=True,timeout=10)
 def test_real_swift_roundtrip_unicode_tabs_lines_and_long_values(self):
  for value in ['', 'Беларусь\rМинск\tBYN, RUB | "quotes" \\ 🚀', 'Длинный текст '*1200]:
   with self.subTest(length=len(value)):
    r=self.run_protocol(request(value));self.assertEqual(r.returncode,0,r.stderr)
    fields={p[1]:dec(p[2]) for l in r.stdout.splitlines() if (p:=l.split('\t'))[0]=='F'}
    self.assertEqual(fields['LICENSEE'],value)
    self.assertIn('N\tsession-1',r.stdout);self.assertIn('A\tclose',r.stdout)
 def test_rejects_missing_nonce_unknown_records_duplicates_and_bad_encoding(self):
  good=request()
  for text in [good.replace('LB1','LB2',1),good.replace('N\tsession-1','N\tbad/session'),good+'\nX\tcommand',good+'\nF\tNUMBER\t\t',good.replace('F\tNUMBER\t'+enc('Номер'),'F\tNUMBER\tZZZZ'),good+'\nN\tother',good.replace('V\t0','V\t9')]:
   with self.subTest(text=text[:20]):self.assertNotEqual(self.run_protocol(text).returncode,0)
 def test_module_required_fields_must_be_in_catalogue(self):
  r=self.run_protocol(request().replace(enc('DOMAIN'),enc('UNKNOWN')))
  self.assertNotEqual(r.returncode,0)
 def test_inactive_and_unselected_types_are_preserved_without_changing_values(self):
  r=self.run_protocol(request()+'\nT\tarchived\t'+enc('Архив')+'\t0\t0\t')
  self.assertEqual(r.returncode,0,r.stderr);self.assertIn('T\tarchived\t0',r.stdout)
 def test_real_appkit_controls_keep_edits_and_reveal_module_fields(self):
  with tempfile.TemporaryDirectory() as d:
   source=Path(d)/'request';target=Path(d)/'response'
   source.write_text(request(),encoding='utf-8')
   r=subprocess.run([str(BINARY),'--ui-check',str(source),str(target)],capture_output=True,text=True,timeout=20)
   self.assertEqual(r.returncode,0,r.stderr)
   fields={p[1]:dec(p[2]) for l in target.read_text().splitlines() if (p:=l.split('\t'))[0]=='F'}
   self.assertEqual(fields['NUMBER'],'UI-CHECK-2026')
   self.assertIn('T\tweb\t1',target.read_text())
 def test_native_mac_entrypoint_and_windows_fallback(self):
  s=(ROOT/'native/vba/STFForm.bas').read_text().split('Public Sub STF_OpenForm()',1)[1].split('End Sub',1)[0]
  self.assertIn('#If Mac Then\n    STF_OpenNative\n#Else\n    STF_OpenVBAForm',s)
  build=(ROOT/'scripts/build-native.sh').read_text();self.assertIn('native/macos-ui/build.sh',build)
  install=(ROOT/'native/macos/postinstall').read_text();self.assertIn('STFNativeUI.scpt',install)
 def test_response_is_checked_before_card_mutation_and_backup_exists(self):
  s=(ROOT/'native/vba/STFNative.bas').read_text().split('Private Sub STF_NativeApply',1)[1]
  mutation=s.index('card.Tables(1).Cell(i, 2).Range.Text =')
  for guard in ['If session <> nonce','If fields.Count <>','FileCopy card.FullName, backup']:
   self.assertLess(s.index(guard),mutation)
  self.assertIn('If card.ReadOnly Then',s)
  self.assertIn('STF_UnhexText',s)
 def test_bridge_private_session_quoted_paths_and_no_payload_in_shell(self):
  s=(ROOT/'native/macos/STFNativeUI.applescript').read_text()
  self.assertIn('dictionaryWithObject:448',s);self.assertIn('dictionaryWithObject:384',s)
  line=next(l for l in s.splitlines() if 'do shell script ' in l)
  self.assertIn('quoted form of requestPath',line);self.assertNotIn('requestText',line)
  self.assertEqual(s.split('end editCard',1)[0].count('removeItemAtPath:folderPath'),2)
if __name__=='__main__':unittest.main(verbosity=2)
