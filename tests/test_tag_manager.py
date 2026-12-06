"""Manager protocol and real AppKit controls, no Word execution."""
from pathlib import Path
import subprocess,tempfile,unittest
from test_native_bridge import BINARY,enc
ROOT=Path(__file__).resolve().parents[1]
def snapshot():
 rows=['LBT1','D\t'+enc('/Library/Договор.docx'),'S\t'+enc('ООО «Клиент»'),'E\t']
 for id,kind,ref,title,text in [('a','f','VF_CLIENT','Клиент','ООО «Пример»'),('b','f','VF_CLIENT','Клиент','ООО «Пример» в подписи'),('c','f','VF_DATE','Дата','2 декабря 2026 года'),('d','b','WEB','Веб','Разрешено использование на сайте'),('C_VF_TOTAL','f','VF_TOTAL','Сумма','Поле подключённого комплекта')]:
  rows.append('\t'.join(['R',id,kind,ref,enc(title),enc(text)]))
 return '\n'.join(rows)
class TagManagerTests(unittest.TestCase):
 def run_manager(self,data):
  with tempfile.TemporaryDirectory() as d:
   p=Path(d);(p/'snapshot').write_text(data);(p/'nonce').write_text('test-session')
   return subprocess.run([str(BINARY),'--tags-check',d,str(p/'render.png')],capture_output=True,text=True,timeout=25)
 def test_actual_appkit_grouped_fields_occurrences_search_and_sections(self):
  result=self.run_manager(snapshot())
  self.assertEqual(result.returncode,0,result.stderr)
  self.assertIn('retained draft',result.stdout)
 def test_duplicate_occurrence_id_rejected(self):
  data=snapshot();data+='\n'+data.splitlines()[4]
  result=self.run_manager(data)
  self.assertNotEqual(result.returncode,0)
  self.assertIn('Повреждено назначение',result.stderr)
 def test_missing_header_rejected(self):
  result=self.run_manager(snapshot().replace('E\t\n',''))
  self.assertNotEqual(result.returncode,0)
 def test_async_launch_does_not_wait_for_window_to_close(self):
  source=(ROOT/'native/macos/STFNativeUI.applescript').read_text().split('on managerStart(',1)[1].split('end managerStart',1)[0]
  self.assertNotIn('open -W',source)
  self.assertIn('open -n',source)
  self.assertIn('dictionaryWithObject:448',source)
 def test_command_is_authenticated_acknowledged_and_scoped_to_document(self):
  source=(ROOT/'native/vba/STFTagManager.bas').read_text()
  self.assertIn('parts(0) <> mNonce',source)
  self.assertIn('ActiveDocument.FullName <> mDocument',source)
  self.assertIn('If succeeded Then mDocument',source)
  native=(ROOT/'native/macos-ui/TagManager.swift').read_text()
  self.assertIn('response.acknowledgement == commandID',native)
  self.assertIn('try? FileManager.default.removeItem(at:folder)',native)
 def test_windows_form_is_modeless_and_errors_stay_in_window(self):
  source=(ROOT/'native/vba/STFTagManager.bas').read_text()
  self.assertIn('TagManagerForm.Show vbModeless',source)
  form=(ROOT/'native/forms/TagManagerForm.frm').read_text()
  self.assertIn('mStatus.Caption = Err.Description',form)
  self.assertNotIn('InputBox',form)
 def test_removal_preserves_text_and_rename_updates_all_linked_occurrences(self):
  source=(ROOT/'native/vba/STFVisual.bas').read_text()
  removal=source.split('Public Sub STF_VisualRemoveID(',1)[1].split('End Sub',1)[0]
  self.assertIn('control.Delete False',removal)
  rename=source.split('Public Sub STF_VisualRename(',1)[1].split('End Sub',1)[0]
  self.assertIn('visual.ref.',rename)
  self.assertIn('card.Save',rename)
if __name__=='__main__': unittest.main()
