"""UI wiring and real-template contracts. VBA execution remains a Word-only check."""
from pathlib import Path
import json,re,unittest,zipfile
from lxml import etree as E
ROOT=Path(__file__).resolve().parents[1]
NS={'r':'http://schemas.microsoft.com/office/2009/07/customui','w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
class NativeEditorTests(unittest.TestCase):
 def test_every_field_has_one_persistent_editor_control(self):
  fields=json.loads((ROOT/'docs/working-byn/card-fields.json').read_text())
  ribbon=E.parse(str(ROOT/'native/customUI/customUI14.xml'))
  editors=ribbon.xpath('//r:editBox[not(starts-with(@tag,"extra:"))]',namespaces=NS)
  self.assertEqual({e.get('tag') for e in editors},{f['key'] for f in fields})
  self.assertEqual(len(editors),len(fields))
  for e in editors:
   self.assertEqual(e.get('getText'),'STFEditor.STF_EditorGetText')
   self.assertEqual(e.get('onChange'),'STFEditor.STF_EditorChange')
   self.assertLessEqual(int(e.get('maxLength')),1024)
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
  ribbon=E.parse(str(ROOT/'native/customUI/customUI14.xml'))
  choices=ribbon.xpath('//r:checkBox',namespaces=NS)
  self.assertEqual(len(choices),24)
  for n in choices:
   self.assertEqual(n.get('getLabel'),'STFEditor.STF_TypeLabel')
   self.assertEqual(n.get('getVisible'),'STFEditor.STF_TypeVisible')
  source=(ROOT/'native/vba/STFEditor.bas').read_text()
  self.assertIn('module.active',source)
  self.assertIn('fieldLabel.',source)
  self.assertNotIn('profile.basic',source)
  self.assertIn('STF_CollectFields',source)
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
