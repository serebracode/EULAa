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
def text(p):return ''.join(p.xpath('.//w:t/text()',namespaces=N))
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
     # Formatting is deliberately normalized in 2.2 (11pt, tables, city/date).
     # Text comparisons above still cover EVERY paragraph, including all legal clauses.
     root=E.fromstring(current['word/document.xml'])
     for prop in root.xpath('//w:r/w:rPr/w:sz',namespaces=N):self.assertEqual(prop.get('{%s}val'%N['w']),'22')
     for paragraph in root.xpath('//w:tbl//w:p',namespaces=N):
      ind=paragraph.find('w:pPr/w:ind',N)
      self.assertEqual(ind.get('{%s}firstLine'%N['w']),'0')
     city=root.xpath('//w:p',namespaces=N)[4 if role.startswith('contract') else 3]
     self.assertEqual(city.xpath('count(.//w:r/w:tab)',namespaces=N),1)
     self.assertEqual(city.find('w:pPr/w:tabs/w:tab',N).get('{%s}val'%N['w']),'right')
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
     if not role.startswith('contract'):self.assertIn('{{AMOUNT}} ({{AMOUNT_WORDS}})',t);self.assertNotIn(') белорусских рублей',t)
    card=read(PACK/'card.docx');root=E.fromstring(card['word/document.xml']);tables=root.xpath('//w:tbl',namespaces=N)
    self.assertEqual(len(tables),2)
    self.assertEqual(len(tables[0].xpath('./w:tr',namespaces=N)),len(fields)+1)
    self.assertEqual(len(tables[1].xpath('./w:tr',namespaces=N)),1)
    self.assertIn(b'STF.kind',card['word/settings.xml'])
if __name__=='__main__':unittest.main(verbosity=2)
