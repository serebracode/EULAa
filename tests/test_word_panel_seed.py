"""The starter library: marking kept every word, blocks are verbatim, the catalogue is sound.

Runs anywhere against the committed seed in word-panel/seed. With LB_CONTRACT_RU pointing at
the retained sources, the seed is also compared with those originals part by part.
"""
from pathlib import Path
import hashlib, json, os, re, unittest, zipfile
from xml.etree import ElementTree as E

ROOT = Path(__file__).resolve().parents[1]
SEED = ROOT / 'word-panel/seed'
SOURCES = Path(os.environ.get('LB_CONTRACT_RU', '')) if os.environ.get('LB_CONTRACT_RU') else None
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
LB = 'urn:licensebuilder:metadata'
N = {'w': W}
ROLES = {'contract': 'STF_Базовая_offline.docx', 'invoice': 'STF-Invoice.docx', 'act': 'STF-Act.docx'}
EXPECTED = {
    'contract': {'LBP_RIGHTS_ARTICLE_3', 'LBV_NUMBER', 'LBV_DATE', 'LBV_CITY', 'LBV_LICENSE_SCOPE', 'LBV_LICENSEE', 'LBV_LICENSEE_PREAMBLE',
                 'LBV_LICENSEE_REPRESENTATIVE', 'LBV_LICENSEE_AUTHORITY', 'LBV_LICENSEE_PHONE', 'LBV_LICENSEE_EMAIL',
                 'LBV_LICENSEE_REQUISITES', 'LBV_LICENSEE_SIGNATORY', 'LBV_LICENSOR_REQUISITES'},
    'invoice': {'LBV_INVOICE_NUMBER', 'LBV_INVOICE_DATE', 'LBV_NUMBER', 'LBV_DATE', 'LBV_CITY', 'LBV_LICENSEE', 'LBV_LICENSEE_PREAMBLE',
                'LBV_LICENSEE_REPRESENTATIVE', 'LBV_LICENSEE_AUTHORITY', 'LBV_LICENSEE_SIGNATORY', 'LBV_AMOUNT', 'LBV_AMOUNT_WORDS',
                'LBV_FONT_NAME', 'LBV_FONT_FEATURES'},
    'act': {'LBV_ACT_DATE', 'LBV_NUMBER', 'LBV_DATE', 'LBV_CITY', 'LBV_LICENSEE_PREAMBLE', 'LBV_LICENSEE_REPRESENTATIVE',
            'LBV_LICENSEE_AUTHORITY', 'LBV_AMOUNT', 'LBV_AMOUNT_WORDS', 'LBV_FONT_NAME', 'LBV_FONT_FEATURES'}}

# What a field covers: its blank or placeholder and nothing else. The requisites and the
# rights zone hold prose by design and are covered by the tests below.
BLANKS = {'NUMBER': r'_{2,}', 'INVOICE_NUMBER': r'_+', 'LICENSE_SCOPE': r'[А-ЯЁA-Z ]+', 'CITY': r'[^\s_]+',
          'DATE': r'«_+»\s+_+\s+20__\s+года|_+\._+_+\._+', 'INVOICE_DATE': r'_+\._+\.[0-9_]{4}', 'ACT_DATE': r'_+\._+\.[0-9_]{4}',
          'LICENSEE_PREAMBLE': r'_{20}', 'LICENSEE_REPRESENTATIVE': r'_{16}', 'LICENSEE_AUTHORITY': r'_{9}',
          'LICENSEE_PHONE': r'_{11}', 'LICENSEE_EMAIL': r'_{16}', 'LICENSEE': r'_{20,}', 'LICENSEE_SIGNATORY': r'_{18}',
          'AMOUNT': r'_{0,5}', 'AMOUNT_WORDS': r'\(_{9}\) белорусских рублей', 'FONT_NAME': r'', 'FONT_FEATURES': r''}
AUTHORITY_PHRASE = 'действующего на основании'


def parts(path):
    with zipfile.ZipFile(path) as z: return {n: z.read(n) for n in z.namelist()}


def document(files): return E.fromstring(files['word/document.xml'])


def paragraphs(root): return root.findall('.//w:p', N)


def text(node): return ''.join(t.text or '' for t in node.iter('{%s}t' % W))


def controls(root):
    out = []
    for sdt in root.iter('{%s}sdt' % W):
        pr = sdt.find('w:sdtPr', N)
        out.append((pr.find('w:tag', N).get('{%s}val' % W), pr.find('w:alias', N).get('{%s}val' % W), sdt.find('w:sdtContent', N)))
    return out


def metadata(files):
    for name, data in files.items():
        if re.fullmatch(r'customXml/item\d+\.xml', name):
            root = E.fromstring(data)
            if root.tag == '{%s}lb' % LB: return json.loads(root.text)
    return None


class StarterLibrary(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        if not SEED.exists(): raise unittest.SkipTest('Run scripts/prepare-library.py first')
        cls.files = {role: parts(SEED / 'templates' / (role + '.docx')) for role in ROLES}
        cls.docs = {role: document(files) for role, files in cls.files.items()}
        cls.catalogue = json.loads((SEED / 'rights/catalogue.json').read_text(encoding='utf-8'))
        cls.sources = SOURCES if SOURCES and (SOURCES / ROLES['contract']).exists() else None

    def test_every_template_carries_its_fields_with_readable_titles(self):
        for role, doc in self.docs.items():
            found = {tag for tag, _, _ in controls(doc)}
            self.assertTrue(EXPECTED[role] <= found, '%s lacks %s' % (role, EXPECTED[role] - found))
            for tag, title, _ in controls(doc):
                self.assertRegex(tag, r'^LB[VP]_[A-Z0-9_]+$', tag)
                self.assertTrue(title and title.strip(), '%s has no title' % tag)

    def test_every_field_covers_only_its_blank(self):
        for role, doc in self.docs.items():
            for tag, _, content in controls(doc):
                if tag[4:] not in BLANKS: continue
                self.assertIsNotNone(re.fullmatch(BLANKS[tag[4:]], text(content)), '%s: %s covers %r' % (role, tag, text(content)))

    def test_no_blank_stays_outside_the_fields_but_signature_lines(self):
        for role, doc in self.docs.items():
            inside = {child for sdt in doc.iter('{%s}sdt' % W) for child in sdt.iter()}
            for paragraph in paragraphs(doc):
                if paragraph in inside: continue
                copy = E.fromstring(E.tostring(paragraph))
                for sdt in copy.findall('.//w:sdt', N): copy.remove(sdt)
                rest = text(copy)
                blanks = [run.group(0) for run in re.finditer(r'(?<!_)_+(?!_)(\s*/)?', rest) if len(run.group(0)) - len(run.group(1) or '') >= 3 and not run.group(1)]
                self.assertEqual(blanks, [], '%s: %r' % (role, rest[:80]))

    def test_authority_field_leaves_the_agreed_phrase_in_the_template(self):
        for role in ROLES:
            self.assertEqual(metadata(self.files[role])['fields']['LBV_LICENSEE_AUTHORITY'].get('phrase'), AUTHORITY_PHRASE, role)

    def test_the_amount_in_words_closes_the_bracket_the_source_leaves_open(self):
        for role in ('invoice', 'act'):
            self.assertEqual(metadata(self.files[role])['fields']['LBV_AMOUNT_WORDS'].get('wrap'), ['(', ')'], role)

    def test_control_ids_are_unique_and_properties_are_schema_ordered(self):
        for role, doc in self.docs.items():
            ids = [s.find('w:sdtPr/w:id', N).get('{%s}val' % W) for s in doc.iter('{%s}sdt' % W)]
            self.assertEqual(len(ids), len(set(ids)), role)
            for sdt in doc.iter('{%s}sdt' % W):
                names = [c.tag.split('}')[1] for c in sdt.find('w:sdtPr', N)]
                self.assertEqual(names, sorted(names, key=['rPr', 'alias', 'tag', 'id'].index), '%s: %s' % (role, names))
                self.assertIsNotNone(sdt.find('w:sdtContent', N))

    def test_metadata_part_describes_the_marked_fields(self):
        for role, files in self.files.items():
            meta = metadata(files)
            self.assertEqual(meta['schema'], 'licensebuilder/metadata/1')
            self.assertEqual(meta['kind'], role)
            marked = {tag for tag, _, _ in controls(self.docs[role]) if tag.startswith('LBV_')}
            self.assertEqual(set(meta['fields']), marked, role)
            for tag, field in meta['fields'].items(): self.assertEqual(field['key'], tag[4:])
        self.assertIn("Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml\"", self.files['contract']['word/_rels/document.xml.rels'].decode())

    def test_zone_holds_the_base_rights_and_the_base_block_repeats_them(self):
        zone = next(content for tag, _, content in controls(self.docs['contract']) if tag == 'LBP_RIGHTS_ARTICLE_3')
        base = document(parts(SEED / 'rights/bazovaya-offline.docx'))
        inside = [text(p) for p in zone.findall('w:p', N)]
        self.assertGreater(len(inside), 5)
        self.assertEqual(inside, [text(p) for p in base.find('w:body', N).findall('w:p', N)])
        heading = [text(p) for p in paragraphs(self.docs['contract']) if text(p).strip().startswith('ПОРЯДОК И РАЗРЕШЕННЫЕ')]
        self.assertEqual(len(heading), 1)
        self.assertTrue(any(text(p).strip().startswith('ИСКЛЮЧЕННЫЕ СПОСОБЫ') for p in paragraphs(self.docs['contract'])))

    def test_catalogue_is_complete_and_serializes_without_loss(self):
        types = self.catalogue['types']
        self.assertEqual(self.catalogue['schema'], 'licensebuilder/rights/1')
        self.assertEqual(len(types), 16)
        self.assertEqual(len({t['id'] for t in types}), len(types))
        self.assertEqual([t['order'] for t in types], sorted(t['order'] for t in types))
        for item in types:
            self.assertRegex(item['id'], r'^[a-z0-9][a-z0-9-]*$')
            self.assertEqual(item['file'], item['id'] + '.docx')
            self.assertTrue((SEED / 'rights' / item['file']).exists(), item['file'])
            self.assertFalse(item['archived'])
            self.assertEqual(len(item['source']['sha256']), 64)
            self.assertTrue(item['title'] and item['createdAt'] and item['updatedAt'])
        self.assertEqual(json.loads(json.dumps(self.catalogue)), self.catalogue)

    def test_every_block_is_a_filled_article_3(self):
        for item in self.catalogue['types']:
            doc = document(parts(SEED / 'rights' / item['file']))
            body = doc.find('w:body', N)
            ps = body.findall('w:p', N)
            self.assertGreater(len(ps), 0, item['id'])
            self.assertTrue(all(text(p).strip() for p in ps), item['id'])
            self.assertEqual([c.tag.split('}')[1] for c in body][-1], 'sectPr')
            self.assertTrue(all(p.find('w:pPr/w:numPr/w:ilvl', N).get('{%s}val' % W) == '1' for p in ps), item['id'])

    def test_settings_carry_defaults_and_no_secrets(self):
        settings = json.loads((SEED / 'state/settings.json').read_text(encoding='utf-8'))
        self.assertEqual(settings['currency'], 'BYN')
        self.assertEqual(settings['bodyFontSize'], 11)
        self.assertIn('Серебряков', settings['licensor']['name'])
        self.assertIn('УНП', settings['licensor']['requisites'])
        self.assertNotRegex(json.dumps(settings), r'(?i)token|ghp_|github_pat_')


@unittest.skipUnless(SOURCES, 'LB_CONTRACT_RU does not point at the retained sources')
class AgainstOriginals(unittest.TestCase):
    def test_marking_keeps_every_paragraph_and_all_other_parts(self):
        for role, name in ROLES.items():
            original, marked = parts(SOURCES / name), parts(SEED / 'templates' / (role + '.docx'))
            self.assertEqual([text(p) for p in paragraphs(document(original))], [text(p) for p in paragraphs(document(marked))], role)
            self.assertEqual(sorted(set(original) - set(marked)), [], role)
            changed = {n for n in original if n in marked and original[n] != marked[n]}
            self.assertLessEqual(changed, {'word/document.xml', 'word/_rels/document.xml.rels', '[Content_Types].xml'}, role)

    def test_blocks_take_verbatim_paragraphs_and_record_the_source(self):
        for item in json.loads((SEED / 'rights/catalogue.json').read_text(encoding='utf-8'))['types']:
            source = SOURCES / item['source']['file']
            self.assertEqual(hashlib.sha256(source.read_bytes()).hexdigest(), item['source']['sha256'], item['id'])
            original, block = parts(source), parts(SEED / 'rights' / item['file'])
            source_text = [text(p) for p in paragraphs(document(original))]
            self.assertTrue(all(text(p) in source_text for p in document(block).find('w:body', N).findall('w:p', N)), item['id'])
            self.assertEqual({n for n in original if n in block and original[n] != block[n]} - {'word/document.xml', 'word/_rels/document.xml.rels', '[Content_Types].xml'}, set(), item['id'])


if __name__ == '__main__': unittest.main(verbosity=2)
