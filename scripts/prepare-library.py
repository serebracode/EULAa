"""Build the Office.js starter library from retained contract sources.

Reads the sources and never modifies them. The output seeds the local library:
content-control marked working copies in templates/, article 3 of every contract variant as a
rights block in rights/ (verbatim paragraphs), the rights catalogue and default settings.
No legal wording is rewritten: marking only wraps existing text in content controls, and the
article 3 paragraphs move unchanged from the frame copy into the matching block.

Usage: python3 scripts/prepare-library.py [--source DIR] [--out DIR]
"""
from pathlib import Path
from copy import deepcopy
import argparse, datetime, hashlib, json, re, sys, zipfile
from lxml import etree as E

ROOT = Path(__file__).resolve().parents[1]
W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships'
DOC_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'
LB_NS = 'urn:licensebuilder:metadata'
N = {'w': W}

# Matched by its opening words: the retained sources differ in the heading's last words.
ARTICLE_3 = 'ПОРЯДОК И РАЗРЕШЕННЫЕ СПОСОБЫ ИСПОЛЬЗОВАНИЯ'
ROLES = [('contract', 'STF_Базовая_offline.docx'), ('invoice', 'STF-Invoice.docx'), ('act', 'STF-Act.docx')]
TITLES = {'NUMBER': 'Номер договора', 'DATE': 'Дата договора', 'CITY': 'Город', 'INVOICE_NUMBER': 'Номер счёта',
          'INVOICE_DATE': 'Дата счёта', 'ACT_DATE': 'Дата акта', 'FONT_NAME': 'Шрифтовой комплекс',
          'FONT_FEATURES': 'Дополнительные характеристики', 'AMOUNT': 'Сумма', 'AMOUNT_WORDS': 'Сумма прописью',
          'LICENSE_SCOPE': 'Название лицензии', 'LICENSEE': 'Лицензиат', 'LICENSEE_PREAMBLE': 'Лицензиат в преамбуле',
          'LICENSEE_REPRESENTATIVE': 'В лице (кого)', 'LICENSEE_AUTHORITY': 'Основание полномочий',
          'LICENSEE_PHONE': 'Телефон лицензиата', 'LICENSEE_EMAIL': 'E-mail лицензиата',
          'LICENSEE_REQUISITES': 'Реквизиты лицензиата', 'LICENSEE_SIGNATORY': 'ФИО под подписью',
          'LICENSOR_REQUISITES': 'Реквизиты лицензиара'}


def q(x): return '{%s}%s' % (W, x)


def text(p): return ''.join(p.xpath('.//w:t/text()', namespaces=N))


def serialize(el): return E.tostring(el, encoding='UTF-8', xml_declaration=True, standalone=True)


def load(path):
    with zipfile.ZipFile(path) as z: return {n: z.read(n) for n in z.namelist()}


def save(files, path):
    path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        for n in sorted(files, key=lambda n: (n != '[Content_Types].xml', n)): z.writestr(n, files[n])


class Ids:
    """Unique content control ids, away from Word's own negative ranges."""
    def __init__(self, doc): self.next = 100000000 + len(doc.xpath('//w:sdtPr/w:id', namespaces=N))

    def take(self):
        self.next += 1
        return self.next


def make_sdt(tag, title, sid, content, rpr=None):
    sdt = E.Element(q('sdt')); pr = E.SubElement(sdt, q('sdtPr'))
    if rpr is not None: pr.append(deepcopy(rpr))
    E.SubElement(pr, q('alias')).set(q('val'), title)
    E.SubElement(pr, q('tag')).set(q('val'), tag)
    E.SubElement(pr, q('id')).set(q('val'), str(sid))
    body = E.SubElement(sdt, q('sdtContent'))
    for child in content: body.append(child)
    return sdt


def plain(p):
    """The paragraph holds its text directly: no text boxes with paragraphs of their own."""
    if p.xpath('.//w:p | .//w:txbxContent', namespaces=N): raise ValueError('Paragraph holds a text box')
    return p


def runs(p):
    """Every run of the paragraph in document order, inside controls and hyperlinks too.

    Character positions count the text of exactly these runs, so they stay valid while
    earlier fields are being wrapped.
    """
    return [r for r in p.iter(q('r'))]


def run_text(r):
    t = r.find(q('t'))
    return '' if t is None else t.text or ''


def single_runs(p):
    """Split the paragraph's runs so that each holds one text, tab or break."""
    for r in runs(p):
        content = [c for c in r if c.tag != q('rPr')]
        if len(content) < 2: continue
        parent, pos = r.getparent(), r.getparent().index(r)
        for c in content:
            r.remove(c)
            clone = E.Element(q('r'), dict(r.attrib))
            if r.find(q('rPr')) is not None: clone.append(deepcopy(r.find(q('rPr'))))
            clone.append(c); parent.insert(pos, clone); pos += 1
        parent.remove(r)


def split_at(p, boundary):
    """Split the text run that has `boundary` inside it."""
    offset = 0
    for r in runs(p):
        value = run_text(r)
        if offset < boundary < offset + len(value):
            cut = boundary - offset
            tail = deepcopy(r)
            for node, part in ((r.find(q('t')), value[:cut]), (tail.find(q('t')), value[cut:])):
                node.text = part; node.set(XML_SPACE, 'preserve')
            r.addnext(tail)
            return
        offset += len(value)


def control_spans(p):
    """Where the paragraph's existing controls lie, in character positions."""
    spans, offset, members = [], 0, {r: sdt for sdt in p.iter(q('sdt')) for r in sdt.iter(q('r'))}
    current = None
    for r in runs(p):
        value = run_text(r)
        if r in members:
            if current is None or current[2] is not members[r]: current = [offset, offset, members[r]]; spans.append(current)
            current[1] = offset + len(value)
        offset += len(value)
    return spans


def wrap_span(p, start, end, tag, title, ids):
    """Wrap text characters [start, end) of paragraph p in an inline content control.

    Tabs and breaks take no character position: one that sits exactly at the start or at the
    end of the span stays outside.
    """
    plain(p)
    if not 0 <= start < end: raise ValueError('Bad span %d..%d for %s' % (start, end, tag))
    single_runs(p)
    for boundary in (start, end): split_at(p, boundary)
    inside, offset = [], 0
    for r in runs(p):
        value = run_text(r)
        if value and start <= offset and offset + len(value) <= end: inside.append(r)
        offset += len(value)
    if not inside: raise ValueError('Nothing to wrap for %s' % tag)
    if len({r.getparent() for r in inside}) != 1: raise ValueError('Field %s would cover text of different containers' % tag)
    parent = inside[0].getparent()
    if parent.tag == q('sdtContent'): raise ValueError('Field %s would overlap an existing control' % tag)
    whole = text(p)
    if ''.join(run_text(r) for r in inside) != whole[start:end]: raise ValueError('Field %s does not cover its span exactly' % tag)
    sdt = make_sdt(tag, title, ids.take(), [deepcopy(r) for r in inside], inside[0].find(q('rPr')))
    parent.insert(parent.index(inside[0]), sdt)
    for r in inside: parent.remove(r)
    return sdt


def wrap_match(p, pattern, key, ids, group=0):
    """Wrap the first match of the pattern that lies outside every existing control."""
    plain(p)
    for m in re.finditer(pattern, text(p)):
        a, b = m.span(group)
        if any(a < end and start < b for start, end, _ in control_spans(p)): continue
        return wrap_span(p, a, b, 'LBV_' + key, TITLES[key], ids)
    raise ValueError('No %r in %r' % (pattern, text(p)[:60]))


def paragraphs(doc): return doc.xpath('//w:p', namespaces=N)


# Words the template itself writes in front of a blank: the value then holds the rest only.
PHRASES = {'LBV_LICENSEE_AUTHORITY': 'действующего на основании'}
# Brackets a value is written inside when the blank they belong to is not closed by itself.
WRAP = {'LBV_AMOUNT_WORDS': ['(', ')']}
# The fields the add-in writes from the rights chosen: not asked of the user.
WRITTEN_BY_PROGRAM = {'LBV_LICENSE_SCOPE', 'LBV_FONT_FEATURES'}


def leading_phrase(doc, sdt):
    """The known phrase that directly precedes this inline control, when the template has it."""
    tag = sdt.find(q('sdtPr')).find(q('tag')).get(q('val'))
    if tag not in PHRASES: return None
    paragraph = sdt.getparent()
    while paragraph is not None and paragraph.tag != q('p'): paragraph = paragraph.getparent()
    for start, end, owner in control_spans(paragraph):
        if owner is sdt and text(paragraph)[:start].rstrip().endswith(PHRASES[tag]): return PHRASES[tag]
    return None


def one(ps, predicate, label):
    found = [p for p in ps if predicate(text(p))]
    if len(found) != 1: raise ValueError('%s: expected one paragraph, found %d' % (label, len(found)))
    return found[0]


def level(p):
    n = p.find(q('pPr') + '/' + q('numPr'))
    return None if n is None else (n.find(q('numId')).get(q('val')), n.find(q('ilvl')).get(q('val')))


def clean_rpr(rpr):
    """A run-property copy without revision marks."""
    if rpr is None: return None
    clone = deepcopy(rpr)
    for c in list(clone):
        if E.QName(c).localname.endswith('Change') or E.QName(c).localname in ('ins', 'del', 'moveFrom', 'moveTo'): clone.remove(c)
    return clone


def align_left(ps):
    """Requisites are input, not justified prose (user decision of 2026-12-02)."""
    for p in ps:
        jc = p.find(q('pPr') + '/' + q('jc'))
        if jc is not None and jc.get(q('val')) == 'both': jc.set(q('val'), 'left')


def wrap_block(ps, key, title, ids):
    """Wrap whole sibling paragraphs in one block-level content control."""
    parent, first = ps[0].getparent(), ps[0]
    if any(x.getparent() is not parent for x in ps): raise ValueError('Block %s crosses parents' % key)
    align_left(ps) if key.startswith('LBV_') else None
    sdt = make_sdt(key, title, ids.take(), [deepcopy(x) for x in ps], clean_rpr(ps[0].find('.//' + q('rPr'))))
    first.addprevious(sdt)
    for x in ps: parent.remove(x)
    return sdt


def cell_paragraphs(p): return p.getparent().xpath('.//w:p', namespaces=N)


def wrap_rest_of_cell(p, key, ids):
    ps = cell_paragraphs(p)
    return wrap_block(ps[ps.index(p):], 'LBV_' + key, TITLES[key], ids)


def empty_cell_control(p, key, ids):
    """A field in an empty table cell: one empty run, formatted like the paragraph mark."""
    single_runs(p)
    if text(p).strip(): raise ValueError('Cell for %s is not empty' % key)
    for c in [c for c in p if c.tag != q('pPr')]: p.remove(c)
    mark = clean_rpr(p.find(q('pPr') + '/' + q('rPr')))
    run = E.Element(q('r'))
    if mark is not None: run.append(deepcopy(mark))
    E.SubElement(run, q('t'))
    p.append(make_sdt('LBV_' + key, TITLES[key], ids.take(), [run], mark))


def article3(ps):
    """Items of article 3: between its heading and the next top-level heading."""
    heading = one(ps, lambda t: t.strip().startswith(ARTICLE_3), 'article 3 heading')
    if level(heading) is None or level(heading)[1] != '0': raise ValueError('Article 3 heading is not a top-level list item')
    start, following = ps.index(heading), None
    for p in ps[start + 1:]:
        if level(p) == (level(heading)[0], '0'):
            following = p; break
    if following is None or not text(following).strip().startswith('ИСКЛЮЧЕННЫЕ СПОСОБЫ'):
        raise ValueError('The heading after article 3 is not the exclusions article')
    items = ps[start + 1:ps.index(following)]
    while items and not text(items[-1]).strip(): items.pop()
    if not items: raise ValueError('Article 3 has no items')
    return items


def party(p, ids):
    """Preamble blanks: 20 underscores the party, 16 the representative, 9 the authority."""
    for count, key in ((20, 'LICENSEE_PREAMBLE'), (16, 'LICENSEE_REPRESENTATIVE'), (9, 'LICENSEE_AUTHORITY')):
        wrap_match(p, r'(?<!_)_{%d}(?!_)' % count, key, ids)


def contract_reference(p, ids):
    wrap_match(p, r'(?<=№)_+', 'NUMBER', ids)
    wrap_match(p, r'_+\._+\._+', 'DATE', ids)


def city_line(ps, date_key, ids):
    p = one(ps, lambda t: t.startswith('г. '), 'city line')
    wrap_match(p, r'(?<=^г. )[^\s]+', 'CITY', ids)
    wrap_match(p, r'«_+»\s*_+\s*20__\s*года' if date_key == 'DATE' else r'_+\._+\.[0-9_]{4}', date_key, ids)


def amount_block(ps, ids):
    p = one(ps, lambda t: t.startswith('Общий размер лицензионного вознаграждения по Договору составляет'), 'amount sentence')
    wrap_match(p, r'_+', 'AMOUNT', ids)
    # Agreed on 2026-12-01 (docs/working-byn): the whole blank block becomes the amount
    # in words. The source leaves the bracket unclosed, so the field takes the bracket
    # with it and the value closes it (see WRAP).
    wrap_match(p, r'\(_+\)\s*белорусских рублей', 'AMOUNT_WORDS', ids)


def price_table(doc, ids):
    table = doc.xpath('//w:tbl', namespaces=N)[0]
    for row in table.findall(q('tr')):
        cells = row.findall(q('tc')); label = text(cells[0]).strip()
        if label == '1.':
            for cell, key in zip(cells[1:], ['FONT_NAME', 'FONT_FEATURES', 'AMOUNT']):
                empty_cell_control(cell.xpath('.//w:p', namespaces=N)[0], key, ids)
        elif label == 'Итого:':
            empty_cell_control(cells[-1].xpath('.//w:p', namespaces=N)[0], 'AMOUNT', ids)


def signature_line(ps, ids):
    p = one(ps, lambda t: re.fullmatch(r'_{3,}\s*/\s*_{3,}\s*', t) is not None, 'licensee signature')
    wrap_match(p, r'(?<=/)_+', 'LICENSEE_SIGNATORY', ids)


def licencee_name(ps, ids):
    """The first underscore-only line of the details table, under «Лицензиат:»."""
    found = [p for p in ps if re.fullmatch(r'_{20,}\s*', text(p)) is not None]
    if not found: raise ValueError('No licensee name line')
    wrap_match(found[0], r'_{20,}', 'LICENSEE', ids)


def mark_contract(doc, ids):
    ps = paragraphs(doc)
    wrap_match(one(ps, lambda t: t.startswith('ЛИЦЕНЗИОННЫЙ ДОГОВОР №'), 'title'), r'(?<=№)_+', 'NUMBER', ids)
    wrap_match(one(ps, lambda t: t.startswith('«ЛИЦЕНЗИЯ «'), 'licence name'), r'(?<=«)[^«»]+(?=»)', 'LICENSE_SCOPE', ids)
    city_line(ps, 'DATE', ids)
    party(one(ps, lambda t: t.startswith('Индивидуальный предприниматель') and 'в лице' in t, 'preamble'), ids)
    contacts = one(ps, lambda t: t.startswith('от Лицензиата: телефон'), 'licensee contacts')
    wrap_match(contacts, r'_+', 'LICENSEE_PHONE', ids); wrap_match(contacts, r'_+', 'LICENSEE_EMAIL', ids)
    wrap_rest_of_cell(one(ps, lambda t: re.fullmatch(r'УНП:\s*\d+', t) is not None, 'licensor UNP'), 'LICENSOR_REQUISITES', ids)
    licencee_name(ps, ids)
    wrap_rest_of_cell(one(ps, lambda t: t.startswith('УНП:') and '_' in t, 'licensee UNP'), 'LICENSEE_REQUISITES', ids)
    signature_line(ps, ids)
    wrap_block(article3(paragraphs(doc)), 'LBP_RIGHTS_ARTICLE_3', 'Статья 3 · права', ids)


def mark_invoice(doc, ids):
    ps = paragraphs(doc)
    wrap_match(one(ps, lambda t: t.startswith('Счет №'), 'invoice number'), r'(?<=№)_+', 'INVOICE_NUMBER', ids)
    contract_reference(one(ps, lambda t: t.startswith('к Лицензионному договору №'), 'contract reference'), ids)
    city_line(ps, 'INVOICE_DATE', ids)
    preamble = one(ps, lambda t: '«Лицензиат»' in t and 'в лице' in t, 'preamble')
    party(preamble, ids); contract_reference(preamble, ids)
    amount_block(ps, ids); price_table(doc, ids); licencee_name(ps, ids); signature_line(ps, ids)


def mark_act(doc, ids):
    ps = paragraphs(doc)
    contract_reference(one(ps, lambda t: t.startswith('по Лицензионному договору №'), 'contract reference'), ids)
    city_line(ps, 'ACT_DATE', ids)
    frame = one(ps, lambda t: t.startswith('В рамках') and '«Лицензиат»' in t, 'preamble')
    contract_reference(frame, ids); party(frame, ids)
    amount_block(ps, ids); price_table(doc, ids)


MARKERS = {'contract': mark_contract, 'invoice': mark_invoice, 'act': mark_act}


def lb_part(files, meta):
    """The add-in's metadata as a custom XML part, in the form Office.js stores it."""
    used = [int(m.group(1)) for n in files for m in [re.search(r'customXml/item(\d+)\.xml$', n)] if m]
    name = 'customXml/item%d.xml' % (max(used + [0]) + 1)
    body = json.dumps(meta, ensure_ascii=False, indent=1).replace('&', '&amp;').replace('<', '&lt;')
    files[name] = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<lb xmlns="%s">%s</lb>' % (LB_NS, body)).encode('utf-8')
    rels = E.fromstring(files['word/_rels/document.xml.rels'])
    taken = {int(r.get('Id')[3:]) for r in rels if re.fullmatch(r'rId\d+', r.get('Id', ''))}
    E.SubElement(rels, '{%s}Relationship' % PKG_REL, Id='rId%d' % (max(taken | {0}) + 1), Type=DOC_REL + '/customXml', Target='../' + name)  # relative to word/
    files['word/_rels/document.xml.rels'] = serialize(rels)
    types = E.fromstring(files['[Content_Types].xml'])
    if not any(c.get('Extension') == 'xml' for c in types if E.QName(c).localname == 'Default'):
        E.SubElement(types, '{%s}Override' % CT_NS, PartName='/' + name, ContentType='application/xml')
    files['[Content_Types].xml'] = serialize(types)


def field_meta(doc, kind, source):
    fields = {}
    for sdt in doc.xpath('//w:sdt', namespaces=N):
        pr = sdt.find(q('sdtPr')); tag = pr.find(q('tag')).get(q('val'))
        if tag.startswith('LBV_'):
            # The name of the licence and the "features" line are written by the add-in from the rights chosen; they are not asked.
            fields[tag] = {'title': pr.find(q('alias')).get(q('val')), 'key': tag[4:], 'required': tag not in WRITTEN_BY_PROGRAM,
                           'multiline': len(sdt.xpath('w:sdtContent/w:p', namespaces=N)) > 1}
            phrase = leading_phrase(doc, sdt)
            if phrase: fields[tag]['phrase'] = phrase
            if tag in WRAP: fields[tag]['wrap'] = WRAP[tag]
    return {'schema': 'licensebuilder/metadata/1', 'kind': kind, 'source': source, 'fields': fields}


def sha(path): return hashlib.sha256(path.read_bytes()).hexdigest()


def slug(value):
    """Same result as the panel's LB.core.slug: Latin text, digits and single dashes."""
    table = {'а': 'a', 'б': 'b', 'в': 'v', 'г': 'g', 'д': 'd', 'е': 'e', 'ё': 'e', 'ж': 'zh', 'з': 'z', 'и': 'i', 'й': 'i', 'к': 'k', 'л': 'l', 'м': 'm', 'н': 'n', 'о': 'o', 'п': 'p', 'р': 'r', 'с': 's', 'т': 't', 'у': 'u', 'ф': 'f', 'х': 'h', 'ц': 'ts', 'ч': 'ch', 'ш': 'sh', 'щ': 'sh', 'ъ': '', 'ы': 'y', 'ь': '', 'э': 'e', 'ю': 'yu', 'я': 'ya'}
    out = ''.join(c if c.isascii() and c.isalnum() else table.get(c, '-') for c in value.lower())
    return re.sub(r'-{2,}', '-', out).strip('-') or 'type'


def type_title(name):
    stem = re.sub(r'^STF_', '', name[:-5])
    stem, mode = stem.rsplit('_', 1) if stem.endswith(('_offline', '_online')) else (stem, '')
    return stem.replace('_', ' ') + (' (%s)' % mode if mode else '')


def licensor_requisites(files):
    doc = E.fromstring(files['word/document.xml'])
    first = one(paragraphs(doc), lambda t: re.fullmatch(r'УНП:\s*\d+', t) is not None, 'licensor UNP')
    lines = [text(p).strip() for p in cell_paragraphs(first)[cell_paragraphs(first).index(first):]]
    return '\n'.join(line for line in lines if line)


def main():
    parser = argparse.ArgumentParser(description='Seed the Office.js library from retained contracts.')
    parser.add_argument('--source', type=Path, default=Path.home() / '_STF/Contract-Ru', help='folder with the retained DOCX')
    parser.add_argument('--out', type=Path, default=ROOT / 'word-panel/seed', help='output library folder')
    args = parser.parse_args()
    now = datetime.datetime.now(datetime.timezone.utc).isoformat(timespec='seconds')
    sources = sorted(p for p in args.source.glob('*.docx') if not p.name.startswith('~$'))
    by_name = {p.name: p for p in sources}
    for role, name in ROLES:
        files = load(by_name[name]); doc = E.fromstring(files['word/document.xml']); ids = Ids(doc)
        MARKERS[role](doc, ids)
        files['word/document.xml'] = serialize(doc)
        lb_part(files, field_meta(doc, role, {'file': name, 'sha256': sha(by_name[name])}))
        save(files, args.out / 'templates' / (role + '.docx'))
        if role == 'contract': requisites = licensor_requisites(files)
    catalogue, used = [], set()
    for source in sources:
        if source.name in ('STF-Invoice.docx', 'STF-Act.docx'): continue
        files = load(source); doc = E.fromstring(files['word/document.xml'])
        items = article3(paragraphs(doc))
        body = doc.find(q('body'))
        for child in [c for c in body if c.tag != q('sectPr')]: body.remove(child)
        for p in items: body.find(q('sectPr')).addprevious(p)
        files['word/document.xml'] = serialize(doc)
        title, base, number = type_title(source.name), slug(type_title(source.name)), 1
        while base + ('' if number == 1 else '-%d' % number) in used: number += 1
        ident = base + ('' if number == 1 else '-%d' % number); used.add(ident)
        lb_part(files, {'schema': 'licensebuilder/metadata/1', 'kind': 'rights-block', 'title': title, 'source': {'file': source.name, 'sha256': sha(source)}})
        save(files, args.out / 'rights' / (ident + '.docx'))
        catalogue.append({'id': ident, 'title': title, 'description': '', 'file': ident + '.docx', 'order': (len(catalogue) + 1) * 10, 'archived': False,
                          'list': 'keep', 'source': {'file': source.name, 'sha256': sha(source), 'importedFrom': 'Contract-Ru'}, 'version': 1, 'createdAt': now, 'updatedAt': now})
    rights = args.out / 'rights'; rights.mkdir(parents=True, exist_ok=True)
    (rights / 'catalogue.json').write_text(json.dumps({'schema': 'licensebuilder/rights/1', 'updatedAt': now, 'types': catalogue}, ensure_ascii=False, indent=1) + '\n', encoding='utf-8')
    (args.out / 'state').mkdir(parents=True, exist_ok=True)
    settings = {'schema': 'licensebuilder/settings/1', 'currency': 'BYN', 'city': 'Минск', 'bodyFontSize': 11,
                'licensor': {'name': 'Индивидуальный предприниматель Серебряков Денис Родионович', 'requisites': requisites},
                'licenseeRequisitesTemplate': 'УНП: \nЮридический адрес: \nБанковские реквизиты: '}
    (args.out / 'state/settings.json').write_text(json.dumps(settings, ensure_ascii=False, indent=1) + '\n', encoding='utf-8')
    print('Prepared %s: 3 templates and %d rights blocks' % (args.out, len(catalogue)))
    return 0


if __name__ == '__main__':
    try: sys.exit(main())
    except (ValueError, KeyError, OSError) as error:
        print('Library not prepared: %s' % error, file=sys.stderr); sys.exit(1)
