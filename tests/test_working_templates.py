"""Package preservation and declared-slot verification for real BYN templates.
Does not execute Word or substitute for Word's InsertFile integration test.
"""
from pathlib import Path
import hashlib,json,re,unittest,zipfile
from lxml import etree as E
ROOT=Path(__file__).resolve().parents[1]
PACK=ROOT/'docs/working-byn'
N={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
def read(path):
    with zipfile.ZipFile(path) as z:return {n:z.read(n) for n in z.namelist()}
def paragraphs(xml):return E.fromstring(xml).xpath('//w:p',namespaces=N)
def text(p):return ''.join((v.text or '') if v.tag=='{%s}t'%N['w'] else ('\t' if v.tag=='{%s}tab'%N['w'] and v.getparent().tag=='{%s}r'%N['w'] else '') for v in p.iter())
class WorkingTemplates(unittest.TestCase):
 def test_only_declared_slots_change_and_opaque_parts_remain(self):
    binding=json.loads((PACK/'bindings.json').read_text())
    for role,info in binding['files'].items():
     original=read(ROOT/'docs'/info['source']);current=read(PACK/(role+'.docx'))
     self.assertEqual(hashlib.sha256((ROOT/'docs'/info['source']).read_bytes()).hexdigest(),info['sha256'])
     self.assertEqual(set(original),set(current))
     for part in original:
      if part not in ['word/document.xml','word/settings.xml']:self.assertEqual(original[part],current[part],part)
     a,b=paragraphs(original['word/document.xml']),paragraphs(current['word/document.xml'])
     self.assertEqual(len(a),len(b))
     expected=[text(p) for p in a]
     for patch in info['patches']:
      i=patch['paragraph'];self.assertEqual(expected[i].count(patch['from']),patch['count']);expected[i]=expected[i].replace(patch['from'],patch['to'])
     # Only the first initially empty position and total are populated; other empty rows remain untouched.
     inserts={'invoice':{13:'{{FONT_NAME}}',14:'{{FONT_FEATURES}}',15:'{{AMOUNT}}',25:'{{AMOUNT}}'},'act':{15:'{{FONT_NAME}}',16:'{{FONT_FEATURES}}',17:'{{AMOUNT}}',27:'{{AMOUNT}}'}}
     for i,value in inserts.get(role,{}).items():self.assertEqual(expected[i],'');expected[i]=value
     self.assertEqual(expected,[text(p) for p in b])
     for index,(old,new) in enumerate(zip(a,b)):
      if (role!='contract' and index==3) or (role=='contract' and index in [125,134]):
       self.assertEqual([E.tostring(v) for v in old.xpath('./w:r/w:rPr',namespaces=N)],[E.tostring(v) for v in new.xpath('./w:r/w:rPr',namespaces=N)])
       continue
      self.assertEqual([E.tostring(v) for v in old.xpath('./w:pPr|./w:r/w:rPr',namespaces=N)],[E.tostring(v) for v in new.xpath('./w:pPr|./w:r/w:rPr',namespaces=N)])
     self.assertEqual([E.tostring(v) for v in E.fromstring(original['word/document.xml']).xpath('//w:sectPr|//w:tblPr|//w:tblGrid',namespaces=N)],[E.tostring(v) for v in E.fromstring(current['word/document.xml']).xpath('//w:sectPr|//w:tblPr|//w:tblGrid',namespaces=N)])
 def test_card_covers_all_fields_and_pack_is_byn(self):
    fields=json.loads((PACK/'card-fields.json').read_text());codes={f['key'] for f in fields}|{'AMOUNT_WORDS'}
    self.assertEqual(len(fields),len({f['key'] for f in fields}))
    for role in ['contract','invoice','act']:
     parts=read(PACK/(role+'.docx'));t=''.join(text(p) for p in paragraphs(parts['word/document.xml']))
     self.assertTrue(set(re.findall(r'\{\{([A-Z_]+)\}\}',t))<=codes)
     self.assertNotIn('{{MODULES}}',t)
     vars=E.fromstring(parts['word/settings.xml']).xpath('//w:docVar',namespaces=N)
     values={v.get('{%s}name'%N['w']):v.get('{%s}val'%N['w']) for v in vars}
     self.assertEqual(values['STF.currency'],'BYN')
     self.assertTrue(values['STF.fixedLicensor'])
     self.assertNotIn('word/vbaProject.bin',parts)
     if role!='contract':self.assertIn('{{AMOUNT}} ({{AMOUNT_WORDS}})',t);self.assertNotIn(') белорусских рублей',t)
    card=read(PACK/'card.docx');root=E.fromstring(card['word/document.xml']);tables=root.xpath('//w:tbl',namespaces=N)
    self.assertEqual(len(tables),2)
    self.assertEqual(len(tables[0].xpath('./w:tr',namespaces=N)),len(fields)+1)
    self.assertEqual(len(tables[1].xpath('./w:tr',namespaces=N)),1)
    self.assertIn(b'STF.kind',card['word/settings.xml'])
if __name__=='__main__':unittest.main(verbosity=2)
