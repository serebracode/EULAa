// A template marked in the pane, as the engine reads it. The pane writes less into the metadata
// than scripts/prepare-library.py does: nothing of the lead-in in front of the authority, and
// "one line" for every field it makes. What the document itself says is read from the document.
//
// Runs with the built-in Node test runner: node --test tests/js/
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

for (const name of ['lb-core', 'lb-xml', 'lb-zip', 'lb-docx', 'lb-fields', 'lb-edit']) require(path.join(__dirname, '../../word-panel/web/lb/' + name + '.js'));
const { LB } = globalThis;
const read = file => new Uint8Array(fs.readFileSync(path.join(__dirname, '../../word-panel/seed', file)));
const field = (fields, key) => fields.find(entry => entry.key === key);

// The starter contract with what only the script writes taken out of its metadata: what is
// left is what the pane writes.
async function asThePaneLeavesIt() {
  const pkg = await LB.docx.open(read('templates/contract.docx'));
  const data = LB.edit.metaOf(pkg);
  for (const props of Object.values(data.fields)) { delete props.phrase; delete props.multiline; }
  LB.docx.setMetadata(pkg, data);
  return pkg;
}

test('the lead-in in front of the authority is read from the document', async () => {
  const fields = LB.docx.describeTemplate(await asThePaneLeavesIt()).fields;
  assert.equal(field(fields, 'LICENSEE_AUTHORITY').phrase, 'действующего на основании');
  // A field that has no lead-in in front of it has none said of it.
  assert.equal(field(fields, 'LICENSEE_REPRESENTATIVE').phrase, '');
});

test('the authority is written once, whichever way it is typed', async () => {
  const model = LB.fields.model({ contract: LB.docx.describeTemplate(await asThePaneLeavesIt()) }, []);
  const form = value => ({ values: { LICENSEE_AUTHORITY: value } });
  // The template writes "действующего на основании" itself: the value holds the rest of the sentence.
  assert.equal(LB.fields.resolve(model.fields, form('Устава'), []).values.LBV_LICENSEE_AUTHORITY, 'Устава');
  assert.equal(LB.fields.resolve(model.fields, form('действующего на основании Устава'), []).values.LBV_LICENSEE_AUTHORITY, 'Устава');
});

test('a control of several paragraphs is a field of several lines, whatever the metadata says', async () => {
  const pkg = await LB.docx.open(read('templates/contract.docx'));
  LB.edit.setProps(pkg, 'LBV_LICENSEE_REQUISITES', { multiline: false });
  const fields = LB.docx.describeTemplate(pkg).fields;
  assert.equal(field(fields, 'LICENSEE_REQUISITES').multiline, true, 'the requisites keep their lines');
  assert.equal(field(fields, 'NUMBER').multiline, false, 'a blank inside a line stays one line');
});
