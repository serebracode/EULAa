// The package-level engine of the Word panel: ZIP, XML, marking and assembly.
// Runs with the built-in Node test runner: node --test tests/js/
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

for (const name of ['lb-core', 'lb-xml', 'lb-zip', 'lb-docx']) require(path.join(__dirname, '../../word-panel/web/lb/' + name + '.js'));
const { LB } = globalThis;
const X = LB.xml;
const SEED = path.join(__dirname, '../../word-panel/seed');
const read = file => new Uint8Array(fs.readFileSync(path.join(SEED, file)));
const text = file => fs.readFileSync(path.join(SEED, file), 'utf8');
const val = node => node ? X.attr(node, 'w:val') : undefined;
const sameBytes = (a, b) => !!a && !!b && a.length === b.length && a.every((byte, index) => byte === b[index]);

// Values for every field of a template, overridden per test.
async function valuesFor(template, extra) {
  const out = {};
  for (const field of template.fields) out[field.tag] = 'значение ' + field.key;
  return Object.assign(out, extra);
}

const PARTY = { LBV_LICENSEE_PREAMBLE: 'ООО «Ромашка»', LBV_LICENSEE_REPRESENTATIVE: 'директора Иванова Ивана Ивановича', LBV_LICENSEE_AUTHORITY: 'Устава' };

// A block typed by a user in another document: plain paragraphs, another font, no list.
async function userBlock() {
  const run = (value, bold) => `<w:r><w:rPr>${bold ? '<w:b/>' : ''}<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr><w:t xml:space="preserve">${value}</w:t></w:r>`;
  const paragraph = (...runs) => `<w:p><w:pPr><w:spacing w:after="160"/></w:pPr>${runs.join('')}</w:p>`;
  const document = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${paragraph(run('Лицензиат вправе использовать Шрифт в интерфейсе мобильных приложений.'))}<w:p/>${paragraph(run('Лицензиат вправе '), run('встраивать', true), run(' Шрифт в PDF.'))}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:body></w:document>`;
  const types = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
  const rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';
  return LB.zip.writeZip(new Map([['[Content_Types].xml', LB.zip.encodeText(types)], ['_rels/.rels', LB.zip.encodeText(rels)], ['word/document.xml', LB.zip.encodeText(document)]]));
}

async function contract(extra, options) {
  const template = await LB.docx.open(read('templates/contract.docx'));
  return LB.docx.build({ template: read('templates/contract.docx'), blocks: [], values: await valuesFor(LB.docx.describeTemplate(template), extra), options });
}

test('zip: the seed packages survive a read-write cycle part for part', async () => {
  for (const file of ['templates/contract.docx', 'templates/invoice.docx', 'templates/act.docx', 'rights/bazovaya-offline.docx']) {
    const parts = await LB.zip.readZip(read(file));
    const again = await LB.zip.readZip(await LB.zip.writeZip(parts));
    assert.deepEqual([...again.keys()], [...parts.keys()], file);
    for (const [name, data] of parts) assert.ok(sameBytes(data, again.get(name)), file + ': ' + name);
  }
  const licence = 'Лицензия «Базовая»';
  assert.equal(LB.zip.decodeText(LB.zip.encodeText(licence)), licence);
});

test('zip: what is not a sound package is refused with a reason', async () => {
  await assert.rejects(LB.zip.readZip(new Uint8Array([1, 2, 3, 4])), { code: 'zip', message: /не является документом Word/ });
  const parts = await LB.zip.readZip(read('templates/act.docx'));
  // A damaged byte of a packed part fails the check sum or the stream.
  const written = await LB.zip.writeZip(parts);
  for (const at of [written.length >> 2, (written.length >> 1) + 7, written.length - 900]) {
    const damaged = written.slice();
    damaged[at] ^= 0xFF;
    await assert.rejects(LB.zip.readZip(damaged), { code: 'zip' }, 'byte ' + at);
  }
  await assert.rejects(LB.docx.open(new Uint8Array(Buffer.from('PK\u0003\u0004' + '\u0000'.repeat(40)))), { code: 'zip' });
});

test('xml: Word parts read and write back unchanged', () => {
  for (const file of ['templates/contract.docx', 'rights/veb-online.docx']) {
    const source = fs.readFileSync(path.join(SEED, file));
    return LB.zip.readZip(new Uint8Array(source)).then(parts => {
      for (const [name, data] of parts) {
        if (!name.endsWith('.xml') && !name.endsWith('.rels')) continue;
        // Whatever declaration a writer used, the part itself reads and writes back unchanged.
        const xml = LB.zip.decodeText(data), body = xml.startsWith('<?') ? xml.slice(xml.indexOf('?>') + 2).replace(/^\r?\n/, '') : xml;
        const pair = /<([A-Za-z0-9:]+)([^>]*?)><\/\1>/g;  // an empty pair and a self-closing tag are the same element
        assert.equal(X.serialize(X.parse(xml).children.find(node => node.type === 'element')).replace(pair, '<$1$2/>'), body.replace(pair, '<$1$2/>'), file + ': ' + name);
      }
    });
  }
});

test('xml: malformed markup is refused, not guessed', () => {
  assert.throws(() => X.parse('<a><b></a>'), { code: 'xml' });
  assert.throws(() => X.parse('<a><b>'), { code: 'xml' });
  assert.throws(() => X.parse('<a>&nbsp;</a>'), { code: 'xml' });
  assert.throws(() => X.parse('<a x=1></a>'), { code: 'xml' });
  assert.equal(X.serializePart(X.parse('<a x="&lt;"/>')), '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<a x="&lt;"/>');
  assert.equal(X.textOf(X.parse('<w:p><w:pPr/><w:r><w:t>А</w:t><w:tab/><w:t xml:space="preserve"> Б</w:t></w:r><w:sdt><w:sdtPr><w:tag w:val="LBV_X"/></w:sdtPr><w:sdtContent><w:r><w:t>В</w:t></w:r></w:sdtContent></w:sdt></w:p>').children[0], true), 'А\t БВ');
});

test('a marked template describes its fields, its zone and the phrases it already writes', async () => {
  const contract = LB.docx.describeTemplate(await LB.docx.open(read('templates/contract.docx')));
  assert.equal(contract.kind, 'contract');
  assert.equal(contract.zone, true);
  assert.equal(contract.zoneNumbered, true);
  assert.deepEqual(contract.fields.map(field => field.key), ['NUMBER', 'LICENSE_SCOPE', 'CITY', 'DATE', 'LICENSEE_PREAMBLE', 'LICENSEE_REPRESENTATIVE', 'LICENSEE_AUTHORITY',
    'LICENSEE_PHONE', 'LICENSEE_EMAIL', 'LICENSOR_REQUISITES', 'LICENSEE', 'LICENSEE_REQUISITES', 'LICENSEE_SIGNATORY']);
  const byKey = Object.fromEntries(contract.fields.map(field => [field.key, field]));
  assert.equal(byKey.DATE.example, '«___» _______________ 20__ года');
  assert.equal(byKey.LICENSEE_PREAMBLE.example, '____________________');
  assert.equal(byKey.LICENSEE_AUTHORITY.phrase, 'действующего на основании');
  assert.equal(byKey.LICENSOR_REQUISITES.multiline, true);
  assert.equal(byKey.NUMBER.multiline, false);
  assert.equal(byKey.LICENSE_SCOPE.title, 'Название лицензии');
  const invoice = LB.docx.describeTemplate(await LB.docx.open(read('templates/invoice.docx')));
  assert.equal(invoice.zone, false);
  assert.deepEqual(invoice.fields.filter(field => field.count > 1).map(field => field.key + '×' + field.count), ['NUMBER×2', 'DATE×2', 'AMOUNT×3']);
  assert.equal(invoice.fields.find(field => field.key === 'AMOUNT_WORDS').example, '(_________) белорусских рублей');
  assert.deepEqual(invoice.fields.find(field => field.key === 'AMOUNT_WORDS').wrap, ['(', ')']);
});

test('every seed block joins the template list unchanged; a block of another kind is renumbered', async () => {
  const template = await LB.docx.open(read('templates/contract.docx'));
  for (const item of JSON.parse(text('rights/catalogue.json')).types) {
    const block = await LB.docx.open(read('rights/' + item.file));
    assert.equal(LB.docx.listModeFor(template, block), 'keep', item.id);
    assert.equal(item.list, 'keep', item.id);
    assert.equal(LB.docx.describeBlock(block).empty, false, item.id);
  }
  assert.equal(LB.docx.listModeFor(template, await LB.docx.open(await userBlock())), 'article');
});

test('a build fills every field with its own value and leaves the rest of the package as it was', async () => {
  const result = await contract({ ...PARTY, LBV_NUMBER: 'СТФ-2026-042', LBV_DATE: '«12» декабря 2026 года', LBV_LICENSEE_REQUISITES: 'УНП: 1\nАдрес: 2' });
  assert.deepEqual(Object.keys(result.report.fields).sort(), (await LB.docx.describeTemplate(await LB.docx.open(read('templates/contract.docx')))).fields.map(field => field.tag).sort());
  const out = await LB.docx.open(result.bytes), template = await LB.docx.open(read('templates/contract.docx'));
  // Gone: the working notes of the template and the add-in reference; changed: the document and its two registers.
  const meta = LB.docx.metadata(template).part;
  const removed = template.names().filter(name => !out.names().includes(name));
  assert.deepEqual(removed.filter(name => name !== meta && !name.startsWith('word/webextensions/')), []);
  assert.equal(out.names().length, template.names().length - removed.length);
  for (const name of out.names()) {
    if (['word/document.xml', '[Content_Types].xml', 'word/_rels/document.xml.rels'].includes(name)) continue;
    assert.ok(sameBytes(template.parts.get(name), out.parts.get(name)), name);
  }
  assert.equal(LB.docx.metadata(out), null, 'a built document carries no working notes');
  assert.equal(result.report.fontResized, 0, 'an empty zone is not counted');
});

test('a build writes values exactly where the blanks were', async () => {
  const result = await contract({ ...PARTY, LBV_NUMBER: 'СТФ-2026-042', LBV_DATE: '«12» декабря 2026 года', LBV_CITY: 'Гомель', LBV_LICENSE_SCOPE: 'БАЗОВАЯ',
    LBV_LICENSEE_PHONE: '+375 29 123-45-67', LBV_LICENSEE_EMAIL: 'info@example.by', LBV_LICENSEE: 'ООО «Ромашка»', LBV_LICENSEE_SIGNATORY: 'Иванов И. И.',
    LBV_LICENSOR_REQUISITES: 'УНП: 1', LBV_LICENSEE_REQUISITES: 'УНП: 2\nЮридический адрес: 3' });
  const lines = LB.docx.paragraphsText((await LB.docx.open(result.bytes)).doc);
  assert.ok(lines.some(line => line.includes('ЛИЦЕНЗИОННЫЙ ДОГОВОР №СТФ-2026-042')), 'number');
  assert.ok(lines.some(line => line.includes('«ЛИЦЕНЗИЯ «БАЗОВАЯ»')), 'licence name');
  assert.ok(lines.some(line => line.includes('г. Гомель') && line.includes('«12» декабря 2026 года')), 'city and date');
  assert.ok(lines.some(line => line.includes('и ООО «Ромашка», в лице директора Иванова Ивана Ивановича, действующего на основании Устава, именуемое в дальнейшем «Лицензиат»')), 'preamble');
  assert.ok(lines.some(line => line.includes('телефон: +375 29 123-45-67, e-mail: info@example.by;')), 'contacts');
  assert.ok(lines.includes('УНП: 2') && lines.includes('Юридический адрес: 3'), 'a multiline value makes paragraphs');
  assert.equal(result.report.scan.blanks.length + result.report.scan.markers.length + result.report.scan.emptyFields.length, 0);
  assert.equal(result.report.scan.signatureLines, 2);
});

test('the rights zone holds the chosen blocks in the chosen order and numbers them as one list', async () => {
  const result = await contract(PARTY, {});
  const template = await LB.docx.open(read('templates/contract.docx'));
  assert.equal(result.report.zone.paragraphs, 1, 'an emptied zone keeps one empty paragraph');
  assert.equal(result.report.zone.onlySelectedBlocks, true);
  const userBytes = await userBlock();
  const blocks = [{ bytes: userBytes, list: 'article' }, { bytes: read('rights/veb-offline.docx'), list: 'keep' }, { bytes: read('rights/bazovaya-offline.docx'), list: 'keep' }];
  const picked = await LB.docx.build({ template: read('templates/contract.docx'), blocks, values: await valuesFor(LB.docx.describeTemplate(template), PARTY), options: { bodyFontSize: 11 } });
  const out = await LB.docx.open(picked.bytes);
  const zone = LB.docx.controls(out.doc).find(control => control.tag === 'LBP_RIGHTS_ARTICLE_3');
  const inside = X.children(zone.content);
  assert.equal(picked.report.zone.blocks, 3);
  assert.equal(picked.report.zone.onlySelectedBlocks, true);
  assert.equal(picked.report.zone.list, true);
  assert.equal(picked.report.renumbered, 2);
  assert.equal(inside.length, 2 + 1 + 15 + 13);
  const texts = async bytes => { const pkg = await LB.docx.open(bytes); return X.children(X.first(pkg.doc, 'w:document', 'w:body')).filter(node => node.name !== 'w:sectPr').map(node => X.textOf(node)); };
  assert.deepEqual(inside.map(node => X.textOf(node)), [...await texts(userBytes), ...await texts(read('rights/veb-offline.docx')), ...await texts(read('rights/bazovaya-offline.docx'))], 'the blocks follow each other in the chosen order, word for word');
  // One list instance for the whole article: the template's own.
  const ids = new Set(inside.filter(node => node.name === 'w:p' && X.textOf(node).trim()).map(node => val(X.first(node, 'w:pPr', 'w:numPr', 'w:numId'))));
  assert.deepEqual([...ids], [val(X.first(X.first((LB.docx.controls(template.doc).find(control => control.tag === 'LBP_RIGHTS_ARTICLE_3').content), 'w:p'), 'w:pPr', 'w:numPr', 'w:numId'))]);
  assert.equal(X.children(out.root('word/numbering.xml'), 'w:num').length, X.children(template.root('word/numbering.xml'), 'w:num').length, 'no list instance was added');
  assert.ok(sameBytes(template.parts.get('word/numbering.xml'), out.parts.get('word/numbering.xml')));
  assert.ok(sameBytes(template.parts.get('word/styles.xml'), out.parts.get('word/styles.xml')));
});

test('a renumbered block takes the item format of the template and keeps its emphasis', async () => {
  const template = await LB.docx.open(read('templates/contract.docx'));
  const picked = await LB.docx.build({ template: read('templates/contract.docx'), blocks: [{ bytes: await userBlock(), list: 'article' }], values: await valuesFor(LB.docx.describeTemplate(template), PARTY), options: { bodyFontSize: 11 } });
  const zone = LB.docx.controls((await LB.docx.open(picked.bytes)).doc).find(control => control.tag === 'LBP_RIGHTS_ARTICLE_3');
  const items = X.children(zone.content);
  assert.equal(val(X.first(items[0], 'w:pPr', 'w:pStyle')), 'ConsPlusNormal');
  assert.equal(val(X.first(items[0], 'w:pPr', 'w:numPr', 'w:ilvl')), '1');
  assert.equal(X.textOf(items[1]).trim(), '', 'an empty paragraph stays empty and unnumbered');
  assert.equal(X.first(items[1], 'w:pPr', 'w:numPr'), null);
  const runs = X.children(items[2], 'w:r');
  assert.ok(X.first(runs[1], 'w:rPr', 'w:b'), 'the emphasized word stays bold');
  assert.equal(val(X.first(runs[0], 'w:rPr', 'w:sz')), '22');
  assert.equal(X.attr(X.first(runs[0], 'w:rPr', 'w:rFonts'), 'w:ascii'), 'Times New Roman');
  assert.equal(X.textOf(items[2]), 'Лицензиат вправе встраивать Шрифт в PDF.');
});

test('a block of another list, style and part brings them along without disturbing the template', async () => {
  const document = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:pPr><w:pStyle w:val="OwnItem"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="90"/></w:numPr></w:pPr><w:r><w:rPr><w:rStyle w:val="OwnEm"/></w:rPr><w:t>Свой пункт</w:t></w:r><w:hyperlink r:id="rId9"><w:r><w:t>Ссылка</w:t></w:r></w:hyperlink></w:p><w:sectPr/></w:body></w:document>';
  const styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="OwnItem"><w:name w:val="Own Item"/><w:basedOn w:val="OwnBase"/></w:style><w:style w:type="paragraph" w:styleId="OwnBase"><w:name w:val="Own Base"/></w:style><w:style w:type="character" w:styleId="OwnEm"><w:name w:val="Own Em"/><w:basedOn w:val="Nowhere"/></w:style></w:styles>';
  const numbering = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="40"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/></w:lvl></w:abstractNum><w:num w:numId="90"><w:abstractNumId w:val="40"/></w:num></w:numbering>';
  const types = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>';
  const rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>';
  const block = await LB.zip.writeZip(new Map([['[Content_Types].xml', LB.zip.encodeText(types)], ['word/document.xml', LB.zip.encodeText(document)], ['word/styles.xml', LB.zip.encodeText(styles)], ['word/numbering.xml', LB.zip.encodeText(numbering)], ['word/_rels/document.xml.rels', LB.zip.encodeText(rels)]]));
  const template = await LB.docx.open(read('templates/contract.docx'));
  assert.equal(LB.docx.listModeFor(template, await LB.docx.open(block)), 'article');
  const picked = await LB.docx.build({ template: read('templates/contract.docx'), blocks: [{ bytes: block, list: 'keep' }], values: await valuesFor(LB.docx.describeTemplate(template), PARTY) });
  const out = await LB.docx.open(picked.bytes);
  const stylesOut = out.root('word/styles.xml');
  assert.deepEqual(X.children(stylesOut, 'w:style').filter(node => /^Own/.test(X.attr(node, 'w:styleId'))).map(node => X.attr(node, 'w:styleId')).sort(), ['OwnBase', 'OwnEm', 'OwnItem']);
  assert.equal(val(X.first(X.children(stylesOut, 'w:style').find(node => X.attr(node, 'w:styleId') === 'OwnItem'), 'w:basedOn')), 'OwnBase');
  assert.equal(X.first(X.children(stylesOut, 'w:style').find(node => X.attr(node, 'w:styleId') === 'OwnEm'), 'w:basedOn'), null, 'a missing base style is dropped');
  const zone = LB.docx.controls(out.doc).find(control => control.tag === 'LBP_RIGHTS_ARTICLE_3');
  const item = X.children(zone.content)[0];
  assert.equal(val(X.first(item, 'w:pPr', 'w:pStyle')), 'OwnItem');
  const abstract = X.attr(X.first(X.first(item, 'w:pPr', 'w:numPr', 'w:numId') && X.children(out.root('word/numbering.xml'), 'w:num').find(node => X.attr(node, 'w:numId') === val(X.first(item, 'w:pPr', 'w:numPr', 'w:numId'))), 'w:abstractNumId'), 'w:val');
  assert.notEqual(abstract, '40', 'the copied definition gets an id of its own');
  const link = X.first(item, 'w:hyperlink');
  const rel = X.children(out.root('word/_rels/document.xml.rels'), 'Relationship').find(node => X.attr(node, 'Id') === X.attr(link, 'r:id'));
  assert.equal(X.attr(rel, 'Target'), 'https://example.com/');
  assert.ok(X.children(out.root('word/_rels/document.xml.rels'), 'Relationship').every(node => X.children(out.root('word/_rels/document.xml.rels'), 'Relationship').filter(other => X.attr(other, 'Id') === X.attr(node, 'Id')).length === 1), 'relationship ids stay unique');
});

test('the main text comes out at the requested size', async () => {
  const sized = await contract(PARTY, { bodyFontSize: 11 });
  assert.ok(sized.report.fontResized > 1000);
  const out = await LB.docx.open(sized.bytes);
  const sizes = new Set(X.findAll(out.doc, node => node.name === 'w:sz').map(node => X.attr(node, 'w:val')));
  assert.deepEqual([...sizes], ['22']);
  assert.equal((await contract(PARTY, {})).report.fontResized, 0);
  await assert.rejects(contract(PARTY, { bodyFontSize: -1 }), { code: 'font-size' });
});

test('a field without a value stops the build before anything is written', async () => {
  const template = await LB.docx.open(read('templates/contract.docx'));
  const values = await valuesFor(LB.docx.describeTemplate(template), PARTY);
  delete values.LBV_NUMBER;
  await assert.rejects(LB.docx.build({ template: read('templates/contract.docx'), blocks: [], values }), { code: 'unfilled', message: /Номер договора/ });
  const dry = await LB.docx.build({ template: read('templates/contract.docx'), blocks: [], values, options: { allowUnfilled: true } });
  assert.deepEqual(dry.report.scan.blanks.map(blank => blank.text).filter(text => text.includes('ДОГОВОР')), ['ЛИЦЕНЗИОННЫЙ ДОГОВОР №__']);
});

test('an empty block, a blank document and a block with notes are refused', async () => {
  const template = await LB.docx.open(read('templates/contract.docx'));
  const values = await valuesFor(LB.docx.describeTemplate(template), PARTY);
  const body = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>%s<w:sectPr/></w:body></w:document>';
  const pack = async xml => LB.zip.writeZip(new Map([['[Content_Types].xml', LB.zip.encodeText('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>')], ['word/document.xml', LB.zip.encodeText(xml)]]));
  const run = await LB.docx.build({ template: read('templates/contract.docx'), blocks: [{ bytes: read('rights/bazovaya-offline.docx'), list: 'keep' }], values });
  await assert.rejects(LB.docx.build({ template: read('templates/contract.docx'), blocks: [{ bytes: await pack(body.replace('%s', '<w:p/>')), list: 'article' }], values }), { code: 'empty-block' });
  await assert.rejects(LB.docx.build({ template: read('templates/contract.docx'), blocks: [{ bytes: await pack(body.replace('%s', '<w:p><w:r><w:t>Текст</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>')), list: 'article' }], values }), { code: 'block-content' });
  assert.ok(run.report.zone.onlySelectedBlocks);
  await assert.rejects(LB.docx.open(await LB.zip.writeZip(new Map([['word/styles.xml', LB.zip.encodeText('<w:styles/>')]]))), { code: 'docx' });
});

test('a zone made by hand without a list keeps the blocks unnumbered and says so', async () => {
  const template = await LB.docx.open(read('templates/contract.docx'));
  const zone = LB.docx.controls(template.doc).find(control => control.tag === 'LBP_RIGHTS_ARTICLE_3');
  for (const paragraph of zone.paragraphs.slice(1)) X.detach(paragraph);
  const keep = X.first(zone.paragraphs[0], 'w:pPr', 'w:numPr');
  X.detach(keep);
  template.touch('word/document.xml');
  const picked = await LB.docx.build({ template: await LB.zip.writeZip(template.entries()), blocks: [{ bytes: await userBlock(), list: 'article' }], values: await valuesFor(LB.docx.describeTemplate(template), PARTY) });
  assert.equal(picked.report.zone.list, false);
  assert.equal(picked.report.renumbered, 0);
  const out = LB.docx.open(picked.bytes);
  assert.equal(LB.docx.listModeFor(template, await LB.docx.open(read('rights/bazovaya-offline.docx'))), 'keep');
});

test('metadata is stored once, read back unchanged and replaced in place', async () => {
  const pkg = await LB.docx.open(await userBlock());
  assert.equal(LB.docx.metadata(pkg), null);
  const data = { schema: 'licensebuilder/metadata/1', kind: 'rights-block', title: 'Мобильные <приложения> & Co', source: { file: 'a.docx' }, fields: { LBV_DOMAIN: { title: 'Домен', required: false } } };
  const part = LB.docx.setMetadata(pkg, data);
  const out = await LB.docx.open(await LB.zip.writeZip(pkg.entries()));
  assert.equal(LB.docx.metadata(out).part, part);
  assert.deepEqual(LB.docx.metadata(out).data, data);
  assert.deepEqual(LB.docx.describeTemplate(out).fields, [], 'notes about a field make none: the control itself does');
  const rels = X.children(out.root('word/_rels/document.xml.rels'), 'Relationship').filter(node => X.attr(node, 'Type').endsWith('/customXml'));
  assert.equal(rels.length, 1);
  assert.equal(X.attr(rels[0], 'Target'), '../' + part);
  LB.docx.setMetadata(pkg, { schema: 'licensebuilder/metadata/1', kind: 'rights-block', title: 'Новое' });
  const again = await LB.docx.open(await LB.zip.writeZip(pkg.entries()));
  assert.equal(LB.docx.metadata(again).part, part);
  assert.equal(LB.docx.metadata(again).data.title, 'Новое');
});

test('the invoice and the act fill every occurrence of their shared fields', async () => {
  for (const role of ['invoice', 'act']) {
    const template = await LB.docx.open(read('templates/' + role + '.docx'));
    const values = await valuesFor(LB.docx.describeTemplate(template), { ...PARTY, LBV_NUMBER: 'СТФ-2026-042', LBV_DATE: '12.12.2026', LBV_AMOUNT: '1200,00', LBV_AMOUNT_WORDS: '(' + LB.moneyWords('1200,00', 'BYN') + ')' });
    const result = await LB.docx.build({ template: read('templates/' + role + '.docx'), blocks: [], values, options: { bodyFontSize: 11 } });
    const out = await LB.docx.open(result.bytes);
    assert.equal(result.report.fields.LBV_NUMBER, 2);
    assert.equal(result.report.fields.LBV_AMOUNT, 3);
    assert.deepEqual([result.report.scan.blanks.length, result.report.scan.markers.length, result.report.scan.emptyFields.length], [0, 0, 0]);
    // The source keeps a direction mark of its own between the two sums.
    assert.match(result.text, /составляет 1200,00\u202c? \(одна тысяча двести белорусских рублей 00 копеек\)\./, role);
    assert.equal(result.report.zone, null);
    assert.equal(LB.docx.metadata(out), null);
  }
});

test('what a finished document must not show is found', () => {
  const doc = X.parse('<w:document xmlns:w="x"><w:body><w:p><w:r><w:t>№__ от {{DATE}}</w:t></w:r></w:p><w:p><w:r><w:t>___________ /Иванов</w:t></w:r></w:p><w:p><w:r><w:t>________</w:t></w:r></w:p><w:p><w:r><w:t>[[LBV_X]]</w:t></w:r></w:p><w:sdt><w:sdtPr><w:tag w:val="LBV_EMPTY"/></w:sdtPr><w:sdtContent><w:r><w:t/></w:r></w:sdtContent></w:sdt></w:body></w:document>');
  const issues = LB.docx.scan(doc);
  assert.deepEqual(issues.signatureLines, 1);
  assert.deepEqual(issues.emptyFields, ['LBV_EMPTY']);
  assert.deepEqual(issues.blanks.map(blank => blank.paragraph), [0, 2]);
  assert.deepEqual(issues.markers.map(marker => marker.paragraph), [0, 3]);
});

test('an add-in reference in a template never reaches a built document', async () => {
  const template = await LB.docx.open(read('templates/contract.docx'));
  template.parts.set('word/webextensions/webextension1.xml', LB.zip.encodeText('<we:webextension xmlns:we="http://schemas.microsoft.com/office/webextensions/webextension/2010/11" id="72f2ada4-6ddb-456f-8f8d-4c409e1281c8"/>'));
  template.putXml('word/webextensions/taskpanes.xml', X.parse('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><wtpr:taskpanes xmlns:wtpr="http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11"/>'));
  const rels = template.root('word/_rels/document.xml.rels');
  X.append(rels, X.element('Relationship', [['Id', 'rId99'], ['Type', DOC_REL + 'taskpanes'], ['Target', 'webextensions/taskpanes.xml']], []));
  X.append(rels, X.element('Relationship', [['Id', 'rId98'], ['Type', DOC_REL + 'webExtension'], ['Target', 'webextensions/webextension1.xml']], []));
  const types = template.root('[Content_Types].xml');
  X.append(types, X.element('Override', [['PartName', '/word/webextensions/webextension1.xml'], ['ContentType', 'application/vnd.ms-office.webextension+xml']], []));
  template.touch('word/_rels/document.xml.rels');
  template.touch('[Content_Types].xml');
  const values = await valuesFor(LB.docx.describeTemplate(template), PARTY);
  const out = await LB.docx.open((await LB.docx.build({ template: await LB.zip.writeZip(template.entries()), blocks: [], values })).bytes);
  assert.equal(out.names().some(name => name.startsWith('word/webextensions/')), false);
  assert.equal(X.children(out.root('word/_rels/document.xml.rels'), 'Relationship').some(node => /webExtension|taskpanes/.test(X.attr(node, 'Type'))), false);
  assert.equal(X.children(out.root('[Content_Types].xml'), 'Override').some(node => (X.attr(node, 'PartName') || '').startsWith('/word/webextensions/')), false);
  const kept = await LB.docx.open((await LB.docx.build({ template: await LB.zip.writeZip(template.entries()), blocks: [], values, options: { stripWorkingParts: false } })).bytes);
  assert.ok(kept.names().includes('word/webextensions/webextension1.xml'));
});

const DOC_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
