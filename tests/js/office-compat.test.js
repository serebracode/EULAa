// What the pane may not rely on in Word: the Office library it loads there replaces some
// built-in methods of JavaScript with its own, which take fewer arguments.
// Runs with the built-in Node test runner: node --test tests/js/*.test.js
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

for (const name of ['lb-core', 'lb-xml', 'lb-zip', 'lb-docx', 'lb-fields', 'lb-rights', 'lb-sync', 'lb-assemble', 'lb-edit']) require(path.join(__dirname, '../../word-panel/web/lb/' + name + '.js'));
const { LB } = globalThis;
const X = LB.xml;
const SEED = path.join(__dirname, '../../word-panel/seed');
const read = file => new Uint8Array(fs.readFileSync(path.join(SEED, file)));
const FILLED = {
  NUMBER: 'СТФ-2026-042', DATE: '2 декабря 2026 года', CITY: 'Минск', INVOICE_NUMBER: 'СФ-2026-007', INVOICE_DATE: '03.12.2026', ACT_DATE: '15.12.2026',
  FONT_NAME: 'Example Sans', LICENSEE: 'ООО «Ромашка»', LICENSEE_REPRESENTATIVE: 'директора Иванова Ивана Ивановича', LICENSEE_AUTHORITY: 'Устава',
  LICENSEE_PHONE: '+375 29 123-45-67', LICENSEE_EMAIL: 'info@example.by', LICENSEE_REQUISITES: 'УНП: 123456789\nЮридический адрес: г. Минск', LICENSEE_SIGNATORY: 'Иванов Иван Иванович',
  AMOUNT: '1200',
};

// What MicrosoftAjax.js, loaded by the page before the engine, does to String (seen in Word's
// own copy of the library, vendor/microsoftajax.js).
function asOfficeLoadsIt() {
  const had = { startsWith: String.prototype.startsWith, endsWith: String.prototype.endsWith };
  String.prototype.startsWith = function (piece) { return this.substr(0, piece.length) === piece; };
  String.prototype.endsWith = function (piece) { return this.substr(this.length - piece.length) === piece; };
  return () => Object.assign(String.prototype, had);
}

test('the engine reads and builds with the String of the Office library, where startsWith has no place', async () => {
  const restore = asOfficeLoadsIt();
  try {
    assert.equal('abc'.startsWith('bc', 1), false, 'the replacement ignores the place, as the one Word loads does');
    const pkg = await LB.docx.open(read('templates/contract.docx'));
    const before = pkg.entries();
    assert.equal(X.findAll(pkg.doc, node => node.name === 'w:p').length > 50, true);
    const after = pkg.entries();
    assert.deepEqual(after.map(entry => entry[0]), before.map(entry => entry[0]), 'every part is there');
    for (const [name, bytes] of after) if (name === 'word/document.xml') assert.equal(new TextDecoder().decode(bytes), new TextDecoder().decode(before.find(entry => entry[0] === name)[1]), 'the document part is written back as it came');
    const catalogue = LB.rights.normalize(JSON.parse(fs.readFileSync(path.join(SEED, 'rights/catalogue.json'), 'utf8')));
    const blocks = ['bazovaya-offline', 'veb-offline'].map(id => ({ item: LB.rights.find(catalogue, id), bytes: read('rights/' + LB.rights.find(catalogue, id).file) }));
    const templates = { contract: read('templates/contract.docx'), invoice: read('templates/invoice.docx'), act: read('templates/act.docx') };
    const result = await LB.assemble.run({ templates, blocks, form: LB.fields.normalizeForm({ values: FILLED, rights: ['bazovaya-offline', 'veb-offline'] }, { currency: 'BYN', city: 'Минск', bodyFontSize: 11, licensor: { requisites: 'УНП: 1' } }), settings: { currency: 'BYN', bodyFontSize: 11 } });
    assert.equal(result.ok, true, result.errors.map(error => error.message).join(' | '));
    assert.deepEqual(result.documents.map(document => document.role), ['contract', 'invoice', 'act']);
    for (const document of result.documents) assert.ok(document.text.includes('ООО «Ромашка»'), document.role);
  } finally { restore(); }
});

test('the scripts of the pane do not call startsWith or endsWith with a place', () => {
  const folder = path.join(__dirname, '../../word-panel/web');
  const used = [];
  for (const name of fs.readdirSync(folder).concat(fs.readdirSync(path.join(folder, 'lb')).map(file => 'lb/' + file))) {
    if (!/\.(js|html)$/.test(name)) continue;
    const source = fs.readFileSync(path.join(folder, name), 'utf8');
    for (const match of source.matchAll(/\.(startsWith|endsWith)\(([^()]*(?:\([^()]*\))?[^()]*)\)/g)) {
      let depth = 0, plain = true;
      for (const char of match[2]) { if (char === '(' || char === '[') depth++; if (char === ')' || char === ']') depth--; if (char === ',' && !depth) plain = false; }
      if (!plain) used.push(name + ': ' + match[0]);
    }
  }
  assert.deepEqual(used, [], 'these would work in a browser and fail in Word');
});
