"""Independent form-storage and reference checks. Does NOT launch Word/MSForms."""
from pathlib import Path
import io,re,struct,unittest,zipfile
import olefile
from oletools.olevba import decompress_stream,VBA_Parser
from oletools.oleform import extract_OleFormVariables
ROOT=Path(__file__).resolve().parents[1]
class NativeFormTests(unittest.TestCase):
 def setUp(self):
  with zipfile.ZipFile(ROOT/'release/native/STFLicenseBuilder.dotm') as z:self.ole=olefile.OleFileIO(io.BytesIO(z.read('word/vbaProject.bin')))
 def tearDown(self):self.ole.close()
 def test_designer_is_real_baseclass_and_independent_parser_accepts_empty_sites(self):
  p=self.ole.openstream('PROJECT').read().decode('mac_cyrillic')
  self.assertIn('BaseClass=LicenseBuilderForm\r\n',p)
  for name in ['\x01CompObj','\x03VBFrame','f','o']:self.assertTrue(self.ole.exists(['LicenseBuilderForm',name]))
  self.assertEqual(extract_OleFormVariables(self.ole,['LicenseBuilderForm']),[])
  self.assertEqual(self.ole.openstream('LicenseBuilderForm/o').read(),b'')
  f=self.ole.openstream('LicenseBuilderForm/f').read()
  self.assertEqual(struct.unpack_from('<BBH',f),(0,4,24))
  self.assertEqual(len(f),38)
  frame=self.ole.openstream('LicenseBuilderForm/\x03VBFrame').read().decode('mac_cyrillic')
  self.assertIn('{C62A69F0-16DC-11CE-9E98-00AA00574A4F}',frame)
 def test_msforms_control_reference_layout(self):
  d=decompress_stream(self.ole.openstream('VBA/dir').read());cursor=d.index(b'\x16\x00\x07\x00\x00\x00MSForms')
  def word():
   nonlocal cursor
   v=struct.unpack_from('<H',d,cursor)[0];cursor+=2;return v
  def number():
   nonlocal cursor
   v=struct.unpack_from('<I',d,cursor)[0];cursor+=4;return v
  def sized():
   nonlocal cursor
   n=number();v=d[cursor:cursor+n];cursor+=n;return v
  self.assertEqual(word(),0x16);self.assertEqual(sized(),b'MSForms')
  self.assertEqual(word(),0x3e);self.assertEqual(sized().decode('utf-16le'),'MSForms')
  self.assertEqual(word(),0x33);self.assertIn(b'0D452EE1-E08F-101A-852E-02608C4D0BB4',sized())
  self.assertEqual(word(),0x2f);size=number();begin=cursor;self.assertIn(b'00000000-0000-0000-0000-000000000000',sized());self.assertEqual(number(),0);self.assertEqual(word(),0);self.assertEqual(cursor-begin,size)
  self.assertEqual(word(),0x30);size=number();begin=cursor;self.assertIn(b'MSForms.exd',sized());self.assertEqual(number(),0);self.assertEqual(word(),0)
  self.assertEqual(d[cursor:cursor+16],bytes.fromhex('e12e450d8fe01a10852e02608c4d0bb4'));cursor+=16
  self.assertEqual(number(),1);self.assertEqual(cursor-begin,size);self.assertEqual(word(),0xf)
 def test_source_has_predeclared_form_and_all_runtime_event_sinks(self):
  source=decompress_stream(self.ole.openstream('VBA/LicenseBuilderForm').read()).decode('mac_cyrillic')
  self.assertIn('Attribute VB_PredeclaredId = True',source)
  self.assertTrue(source.replace('\r\n','\n').strip().endswith((ROOT/'native/forms/LicenseBuilderForm.frm').read_text().strip()))
  handler=decompress_stream(self.ole.openstream('VBA/CSTFFormEvent').read()).decode('mac_cyrillic')
  for kind in ['MSForms.CheckBox','MSForms.TextBox','MSForms.CommandButton','MSForms.ComboBox']:self.assertIn(kind,handler)
 def test_modal_form_returns_before_word_build_and_no_startup_show(self):
  source=(ROOT/'native/vba/STFForm.bas').read_text()
  self.assertLess(source.index('LicenseBuilderForm.Show vbModal'),source.index('STF_BuildCard'))
  form=(ROOT/'native/forms/LicenseBuilderForm.frm').read_text()
  self.assertNotIn('STF_BuildCard',form)
  core=(ROOT/'native/vba/STFCore.bas').read_text().split('Public Sub AutoExec()',1)[1].split('End Sub',1)[0]
  self.assertNotIn('STF_OpenForm',core)
  self.assertNotIn('.Show',core)
 def test_navigation_flushes_values_before_removing_page_controls(self):
  source=(ROOT/'native/forms/LicenseBuilderForm.frm').read_text()
  selector=source.split('Public Sub SelectorChanged(',1)[1].split('End Sub',1)[0]
  self.assertIn('FieldChanged key, value',selector)
  action=source.split('Public Sub Action(',1)[1].split('End Sub',1)[0]
  self.assertLess(action.index('FlushFields'),action.index('Case "previous", "next"'))
  self.assertIn('If handler.Editor Is Nothing Then',source)
  self.assertIn('value = CStr(handler.Selector.Value)',source)
  self.assertIn('If mDrawing Or mBusy Then Exit Sub',selector)
 def test_layout_uses_host_work_area_and_no_body_wheel_dependency(self):
  source=(ROOT/'native/forms/LicenseBuilderForm.frm').read_text()
  self.assertIn('Application.UsableHeight',source)
  self.assertIn('Application.UsableWidth',source)
  self.assertIn('mBody.ScrollBars = 0',source)
  self.assertIn('capacity = mCapacity - 8',source)
  self.assertIn('used + FieldHeight(key) > capacity',source)
  self.assertIn('control.Top + control.Height > mBody.Height',source)
  self.assertIn('LicenseBuilderForm.VerifyPages',(ROOT/'native/vba/STFTests.bas').read_text())
 def test_semantic_sections_and_native_list_geometry(self):
  source=(ROOT/'native/forms/LicenseBuilderForm.frm').read_text()
  self.assertNotIn('mPagePicker',source)
  self.assertIn('Array("Права", "Документ", "Лицензиат", "Лицензиар")',source)
  self.assertIn('groups = Array(0, 3, 1, 2)',source)
  library=source.split('Private Sub DrawLibrary()',1)[1].split('End Sub',1)[0]
  self.assertLess(library.index('mTypeList.ColumnCount'),library.index('mTypeList.Width ='))
  self.assertLess(library.index('Next i'),library.index('mTypeList.Width ='))
  self.assertIn('mTypeList.IntegralHeight = False',library)
 def test_launcher_is_manual_and_creates_no_blank_document(self):
  source=(ROOT/'native/macos/OpenLicenseBuilder.applescript').read_text()
  self.assertIn('run VB macro macro name "STFLicenseBuilder.STFForm.STF_OpenForm"',source)
  self.assertNotIn('make new document',source.lower())
  self.assertNotIn('do shell script',source.lower())
if __name__=='__main__':unittest.main(verbosity=2)
