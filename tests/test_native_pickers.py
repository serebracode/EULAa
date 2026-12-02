"""Exercise picker protocol/cancellation in native AppleScript, with UI mocked.
No Word, Keychain, network or real selection dialog is invoked.
"""
from pathlib import Path
import json,re,subprocess,sys,tempfile,unittest
ROOT=Path(__file__).resolve().parents[1]
def quote(value):return json.dumps(value,ensure_ascii=False)
@unittest.skipUnless(sys.platform=='darwin','Native AppleScript requires macOS')
class NativePickers(unittest.TestCase):
 def run_picker(self,kind='docx',path='/private/tmp/Тестовый договор.DOCX',error=None,initial='',expect_folder=False):
    source=(ROOT/'native/macos/STFSync.applescript').read_text()
    name='chooseDocxPath' if kind=='docx' else 'chooseLibraryFolderPath'
    signature='promptText, initialFolder' if kind=='docx' else ''
    body='return '+quote(path)
    if error is not None:body='error "PICKER_TEST_ERROR" number '+str(error)
    if expect_folder:body='if initialFolder is missing value then error "Initial folder lost"\n'+body
    replacement='on '+name+'('+signature+')\n'+body+'\nend '+name
    source=re.sub(r'on '+name+r'\([^)]*\).*?end '+name,replacement,source,flags=re.S)
    call='pickDocx("Choose DOCX" & tab & '+quote(initial)+')' if kind=='docx' else 'pickLibraryFolder("")'
    source+='\non run\nreturn '+call+'\nend run\n'
    result=subprocess.run(['osascript','-l','AppleScript','-'],input=source,text=True,capture_output=True,check=True)
    return result.stdout.rstrip('\r\n')
 def test_selected_docx_path_preserves_unicode_spaces_and_case(self):
    self.assertEqual(self.run_picker(),'/private/tmp/Тестовый договор.DOCX')
 def test_docx_cancel_is_empty(self):self.assertEqual(self.run_picker(error=-128),'')
 def test_wrong_extension_is_rejected(self):self.assertTrue(self.run_picker(path='/private/tmp/not-a-word.txt').startswith('ERROR:'))
 def test_picker_error_is_reported(self):self.assertEqual(self.run_picker(error=7),'ERROR:PICKER_TEST_ERROR')
 def test_existing_initial_folder_is_used(self):
    with tempfile.TemporaryDirectory(prefix='stf-picker-') as folder:
     self.assertTrue(self.run_picker(initial=folder,expect_folder=True).endswith('.DOCX'))
 def test_missing_initial_folder_falls_back(self):self.assertTrue(self.run_picker(initial='/private/tmp/stf-missing-picker-folder-unique').endswith('.DOCX'))
 def test_folder_path_is_normalized_and_cancel_is_empty(self):
    self.assertEqual(self.run_picker(kind='folder',path='/private/tmp/Моя библиотека/'),'/private/tmp/Моя библиотека')
    self.assertEqual(self.run_picker(kind='folder',error=-128),'')
 def test_mac_branch_does_not_invoke_filedialog(self):
    source=(ROOT/'native/vba/STFStorage.bas').read_text()
    for name in ['STF_ChooseRoot','STF_PickDocx']:
     body=re.search(r'Public (?:Sub|Function) '+name+r'\(.*?End (?:Sub|Function)',source,re.S).group()
     mac=body.split('#If Mac Then')[1].split('#Else')[0]
     self.assertNotIn('FileDialog',mac)
     self.assertIn('AppleScriptTask',mac)
    self.assertIn('GrantAccessToMultipleFiles(candidates)',source)
if __name__=='__main__':unittest.main(verbosity=2)
