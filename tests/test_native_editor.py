"""UI wiring and real-template contracts. VBA execution remains a Word-only check."""
from pathlib import Path
import json,re,unittest,zipfile
from lxml import etree as E
ROOT=Path(__file__).resolve().parents[1]
NS={'r':'http://schemas.microsoft.com/office/2009/07/customui','w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
class NativeEditorTests(unittest.TestCase):
 def test_vertical_form_uses_persistent_dynamic_fields(self):
  source=(ROOT/'native/forms/LicenseBuilderForm.frm').read_text()
  self.assertIn('For row = 2 To card.Tables(1).Rows.Count',source)
  self.assertIn('If STF_FormNeeded(key) Then',source)
  self.assertIn('STF_EditorPut',source)
  ribbon=E.parse(str(ROOT/'native/customUI/customUI14.xml'))
  self.assertEqual(len(ribbon.xpath('//r:tab',namespaces=NS)),1)
  self.assertFalse(ribbon.xpath('//r:editBox',namespaces=NS))
 def test_ribbon_callbacks_exist_with_declared_return_parameters(self):
  ribbon=E.parse(str(ROOT/'native/customUI/customUI14.xml'))
  for node in ribbon.iter():
   for attribute in ['getText','getPressed','onChange','onAction','getVisible','getLabel','getContent']:
    callback=node.get(attribute)
    if not callback:continue
    module,method=callback.split('.')
    source=(ROOT/'native/vba'/f'{module}.bas').read_text()
    self.assertRegex(source,rf'Public Sub {method}\(')
  self.assertNotIn('VBProject',(ROOT/'native/vba/STFEditor.bas').read_text())
 def test_types_are_data_driven_and_can_be_archived(self):
  source=(ROOT/'native/forms/LicenseBuilderForm.frm').read_text()
  self.assertIn('For row = 2 To card.Tables(2).Rows.Count',source)
  self.assertIn('control.Caption = STF_Cell',source)
  self.assertIn('type.active.',source)
  self.assertNotIn('To 24',source)
  backend=(ROOT/'native/vba/STFEditor.bas').read_text()
  self.assertIn('module.active',backend)
  self.assertIn('fieldLabel.',backend)
  self.assertNotIn('profile.basic',backend)
 def test_preamble_and_signature_slots_are_separate(self):
  for role in ['contract','invoice','act','contract-common']:
   with zipfile.ZipFile(ROOT/f'docs/working-byn/{role}.docx') as z:r=E.fromstring(z.read('word/document.xml'))
   text=''.join(r.xpath('//w:t/text()',namespaces=NS))
   self.assertIn('{{LICENSEE_PREAMBLE}}',text)
   self.assertIn('{{LICENSEE_AUTHORITY}}',text)
   self.assertNotIn('действующего на основании {{',text)
   if role!='act':self.assertIn('{{LICENSEE_SIGNATORY}}',text)
 def test_common_template_changes_only_article3_and_title_text(self):
  def read(name):
   with zipfile.ZipFile(ROOT/'docs/working-byn'/name) as z:return E.fromstring(z.read('word/document.xml'))
  original=read('contract.docx');common=read('contract-common.docx')
  text=lambda n:''.join(n.xpath('.//w:t/text()',namespaces=NS))
  body=original.find('w:body',NS);expected=[text(n) for n in body]
  start=next(i for i,t in enumerate(expected) if 'ПОРЯДОК И РАЗРЕШЕННЫЕ' in t)
  end=next(i for i,t in enumerate(expected) if i>start and 'ИСКЛЮЧЕННЫЕ СПОСОБЫ' in t)
  expected[start+1:end]=['{{MODULES}}'];expected[1]='{{LICENSE_SCOPE}}'
  self.assertEqual(expected,[text(n) for n in common.find('w:body',NS)])
  self.assertFalse(any((ROOT/'docs/working-byn').glob('rights-*.docx')))
 def test_sync_includes_common_template_and_refreshes_catalogue(self):
  source=(ROOT/'native/vba/STFSync.bas').read_text()
  self.assertIn('"contract-common"',source)
  self.assertIn('STF_RefreshTypes',source)
  self.assertIn('lastCaption',source)
if __name__=='__main__':unittest.main(verbosity=2)
