// Changes to the markup of a document made on the package itself, and the imitation of Word
// the pane is tested with outside Word.
// Runs with the built-in Node test runner: node --test tests/js/*.test.js
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

for (const name of ['lb-core', 'lb-xml', 'lb-zip', 'lb-docx', 'lb-fields', 'lb-rights', 'lb-sync', 'lb-assemble', 'lb-edit']) require(path.join(__dirname, '../../word-panel/web/lb/' + name + '.js'));
const { LB } = globalThis;
const X = LB.xml;
const mock = require('../panel/word-mock.js').create();
const SEED = path.join(__dirname, '../../word-panel/seed');
const read = file => new Uint8Array(fs.readFileSync(path.join(SEED, file)));
const text = pkg => X.textOf(pkg.doc, true);
const tagged = (pkg, tag) => LB.docx.controls(pkg.doc).filter(control => control.tag === tag);

test('a field named as the form names it is that field; another name makes a field of its own', async () => {
  assert.deepEqual(LB.edit.knownField(' номер Договора '), { key: 'NUMBER', tag: 'LBV_NUMBER', label: 'Номер договора' });
  assert.equal(LB.edit.knownField('Срок поставки'), null);
  assert.equal(LB.edit.knownField(''), null);
  const pkg = await LB.docx.open(read('templates/contract.docx'));
  const fresh = LB.edit.mark(pkg, 'LBV_SROK_POSTAVKI', 'Срок поставки');
  assert.equal(fresh.required, true);
  assert.equal(fresh.key, undefined, 'a field of its own is known by its tag');
  const known = LB.edit.mark(pkg, 'LBV_DATE', 'Дата договора');
  assert.equal(known.key, 'DATE');
  assert.equal(known.phrase, undefined);
  const stored = LB.edit.metaOf(pkg).fields;
  assert.equal(stored.LBV_SROK_POSTAVKI.key, undefined, 'a field of its own is known by its tag');
  assert.equal(stored.LBV_DATE.key, 'DATE');
  const described = LB.edit.describe(pkg);
  assert.equal(described.fields.find(field => field.key === 'NUMBER').key, 'NUMBER');
  assert.equal(described.meta.kind, 'contract');
  assert.equal(described.zone.numbered, true);
  assert.equal(described.fields.find(field => field.tag === 'LBV_CITY').occurrences.length, 1);
});

test('a field is renamed in every place it is written, and only there', async () => {
  const pkg = await LB.docx.open(read('templates/invoice.docx'));
  const before = text(pkg);
  assert.equal(LB.edit.rename(pkg, 'LBV_NUMBER', 'Номер договора поставки'), true);
  assert.equal(LB.edit.rename(pkg, 'LBV_NOPE', 'Куда-нибудь'), false);
  assert.equal(tagged(pkg, 'LBV_NUMBER').length, 2);
  for (const control of tagged(pkg, 'LBV_NUMBER')) assert.equal(control.title, 'Номер договора поставки');
  assert.equal(LB.edit.metaOf(pkg).fields.LBV_NUMBER.title, 'Номер договора поставки');
  assert.equal(text(pkg), before);
  assert.throws(() => LB.edit.rename(pkg, 'LBV_NUMBER', '  '), { code: 'field' });
  const again = await LB.docx.open(await LB.edit.save(pkg));
  assert.equal(LB.docx.describeTemplate(again).fields.find(field => field.key === 'NUMBER').title, 'Номер договора поставки');
});

test('whether a field has to be filled and whether it holds lines are kept with the template', async () => {
  const pkg = await LB.docx.open(read('templates/act.docx'));
  LB.edit.setProps(pkg, 'LBV_ACT_DATE', { required: false });
  LB.edit.setProps(pkg, 'LBV_CITY', { multiline: true });
  const again = await LB.docx.open(await LB.edit.save(pkg));
  const fields = Object.fromEntries(LB.docx.describeTemplate(again).fields.map(field => [field.key, field]));
  assert.equal(fields.ACT_DATE.required, false);
  assert.equal(fields.CITY.multiline, true);
  assert.equal(fields.ACT_DATE.title, 'Дата акта', 'what is not said stays as it was');
});

test('a tag comes off every control that carries it, and the text of each stays', async () => {
  const pkg = await LB.docx.open(read('templates/invoice.docx'));
  const before = text(pkg);
  assert.equal(LB.edit.removeTag(pkg, 'LBV_NUMBER'), 2);
  assert.equal(tagged(pkg, 'LBV_NUMBER').length, 0);
  assert.equal(text(pkg), before);
  assert.equal(LB.edit.metaOf(pkg).fields.LBV_NUMBER, undefined);
  assert.equal(LB.edit.removeTag(pkg, 'LBV_NUMBER'), 0);
  assert.equal(LB.edit.removeTag(pkg, LB.docx.ZONE), 0, 'the invoice has no rights zone');
  const contract = await LB.docx.open(read('templates/contract.docx'));
  const whole = text(contract), zone = LB.edit.zoneOf(contract);
  assert.ok(zone.paragraphs > 3 && zone.numbered);
  assert.equal(LB.edit.removeTag(contract, LB.docx.ZONE), 1);
  assert.equal(LB.edit.zoneOf(contract), null);
  assert.equal(text(contract), whole);
});

test('a document becomes a template of the library that says what it is and where it came from', async () => {
  const made = await LB.edit.template(read('rights/bazovaya-offline.docx'), { kind: 'contract', source: { file: 'Договор.docx' } });
  assert.equal(made.meta.kind, 'contract');
  assert.equal(made.meta.source.file, 'Договор.docx');
  assert.equal(made.zone, null);
  assert.deepEqual(made.fields, []);
  const again = await LB.docx.open(made.bytes);
  assert.equal(LB.docx.describeTemplate(again).kind, 'contract');
  // A template opened from the library keeps where it came from unless a new origin is named.
  const original = LB.edit.metaOf(await LB.docx.open(read('templates/invoice.docx')));
  const kept = await LB.edit.template(read('templates/invoice.docx'), { kind: 'invoice' });
  assert.deepEqual(kept.meta.source, original.source);
  assert.equal(kept.fields.length, 14, 'every field once');
});

test('the imitation of Word marks part of a paragraph, across runs, and keeps the text whole', async () => {
  await mock.open(read('rights/bazovaya-offline.docx'), 'file:///tmp/block.docx');
  const whole = mock.text();
  mock.select({ find: 'ользование Лицензиатом Ш' });
  const context = mock.context();
  const selection = context.document.getSelection();
  assert.equal(selection.text, 'ользование Лицензиатом Ш');
  const made = selection.insertContentControl();
  made.tag = 'LBV_TEST'; made.title = 'Проверка';
  assert.equal(mock.text(), whole);
  assert.deepEqual(mock.controls().map(item => [item.tag, item.title, item.text]), [['LBV_TEST', 'Проверка', 'ользование Лицензиатом Ш']]);
  assert.equal(tagged(mock.state.pkg, 'LBV_TEST').length, 1);
  // What came out of the runs around it still reads the same.
  const paragraph = X.findAll(mock.state.pkg.doc, node => node.name === 'w:p')[7];
  assert.match(X.textOf(paragraph), /^Использование Лицензиатом Шрифтового комплекса/);
  const again = await LB.docx.open(await mock.bytes());
  assert.equal(X.textOf(again.doc, true), whole);
  assert.equal(LB.docx.describeTemplate(again).fields[0].title, 'Проверка');
});

test('the imitation of Word marks whole paragraphs as one control at block level', async () => {
  await mock.open(read('rights/bazovaya-offline.docx'));
  const whole = mock.text();
  // Part of two paragraphs at once is neither of the two.
  mock.select({ start: 10, end: 400 });
  assert.throws(() => mock.context().document.getSelection().insertContentControl(), /whole paragraphs/);
  mock.select({ from: 'Лицензиат вправе использовать Шрифт в оформлении', to: 'Лицензиат вправе использовать Шрифт для подготовки' });
  const made = mock.context().document.getSelection().insertContentControl();
  made.tag = LB.docx.ZONE;
  const zone = LB.edit.zoneOf(mock.state.pkg);
  assert.deepEqual([zone.paragraphs, zone.numbered], [2, true]);
  assert.equal(mock.text(), whole);
  assert.equal(tagged(mock.state.pkg, LB.docx.ZONE)[0].sdt.parent.name, 'w:body');
  const described = LB.edit.describe(mock.state.pkg);
  assert.equal(described.zone.paragraphs, 2);
  mock.select({ find: 'Лицензиат вправе использовать Шрифт в оформлении' });
  assert.throws(() => mock.context().document.getSelection().insertContentControl(), /does not mark/, 'inside the control made just now');
});

test('a control lets go of its text when asked, and takes it when not', async () => {
  await mock.open(read('rights/bazovaya-offline.docx'));
  const whole = mock.text();
  mock.select({ find: 'Print&Preview' });
  mock.context().document.getSelection().insertContentControl().tag = 'LBV_X';
  const first = mock.context().document.contentControls.getByTag('LBV_X').items[0];
  first.delete(true);
  assert.equal(mock.controls().length, 0);
  assert.equal(mock.text(), whole);
  mock.select({ find: 'Print&Preview' });
  mock.context().document.getSelection().insertContentControl().tag = 'LBV_X';
  mock.context().document.contentControls.getByTag('LBV_X').items[0].delete(false);
  assert.equal(mock.controls().length, 0);
  assert.ok(!mock.text().includes('Print&Preview'));
});

test('a block cut out of a document holds what was selected, nothing else, with its list', async () => {
  await mock.open(read('rights/bazovaya-offline.docx'), 'file:///tmp/source.docx');
  const paragraphs = LB.docx.paragraphsText(mock.state.pkg.doc);
  mock.select({ from: 'Лицензиат вправе использовать Шрифт в оформлении', to: 'Лицензиат вправе использовать Шрифт для подготовки' });
  mock.context().document.getSelection().insertContentControl().tag = LB.edit.CUT;
  const cut = await LB.edit.cutBlock(await mock.bytes(), { title: 'Веб-фрагмент', source: { file: 'source.docx' } });
  assert.equal(cut.title, 'Веб-фрагмент');
  assert.equal(cut.paragraphs, 2);
  assert.equal(cut.text, paragraphs[1] + '\n' + paragraphs[2]);
  const block = await LB.docx.open(cut.bytes);
  assert.equal(LB.docx.metadata(block).data.kind, 'rights-block');
  assert.equal(LB.docx.controls(block.doc).length, 0, 'the marker is not a field');
  const contract = await LB.docx.open(read('templates/contract.docx'));
  assert.equal(LB.docx.listModeFor(contract, block), 'keep', 'the list is the one the contract knows');
  const built = await LB.docx.build({ template: read('templates/contract.docx'), blocks: [{ bytes: cut.bytes }], values: { LBV_NUMBER: '1' }, options: { allowUnfilled: true } });
  assert.equal(built.report.zone.onlySelectedBlocks, true);
  assert.equal(built.report.zone.paragraphs, 2);

  // Part of a paragraph becomes a block of that paragraph with nothing but the fragment.
  await mock.open(read('rights/bazovaya-offline.docx'));
  mock.select({ find: 'ользование Лицензиатом Ш' });
  mock.context().document.getSelection().insertContentControl().tag = LB.edit.CUT;
  const fragment = await LB.edit.cutBlock(await mock.bytes(), { title: 'Фрагмент' });
  assert.deepEqual([fragment.paragraphs, fragment.text], [1, 'ользование Лицензиатом Ш']);
  await assert.rejects(LB.edit.cutBlock(fragment.bytes, { title: 'Ещё' }), { code: 'cut' }, 'the marker does not go into the block');
});

test('what a custom XML part of the document holds survives the file, and goes when deleted', async () => {
  await mock.open(read('rights/bazovaya-offline.docx'));
  const document = mock.context().document;
  assert.equal(document.customXmlParts.getByNamespace(LB.docx.LB_NS).items.length, 1, 'the block carries its own metadata');
  const part = document.customXmlParts.getByNamespace(LB.docx.LB_NS).items[0];
  part.setXml('<lb xmlns="urn:licensebuilder:metadata">{"kind":"x"}</lb>');
  let again = await LB.docx.open(await mock.bytes());
  assert.equal(LB.docx.metadata(again).data.kind, 'x', 'the same part is rewritten in place, as Word does');
  assert.equal(document.customXmlParts.getByNamespace('urn:nothing').items.length, 0);
  const other = document.customXmlParts.add('<note xmlns="urn:note">Запись</note>');
  again = await LB.docx.open(await mock.bytes());
  assert.equal(LB.docx.metadata(again).data.kind, 'x', 'the metadata is still found beside a part of another namespace');
  other.delete();
  again = await LB.docx.open(await mock.bytes());
  assert.equal([...again.names()].filter(name => name.startsWith('customXml/') && !name.includes('_rels') && !name.includes('Props')).length, 2, 'the bibliography and the metadata stay');
  assert.equal(LB.docx.metadata(again).data.kind, 'x');
});
