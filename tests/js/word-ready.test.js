const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const fs = require('node:fs');
const path = require('node:path');

const source = fs.readFileSync(path.join(__dirname, '../../word-panel/web/lb/lb-word.js'), 'utf8');

test('Word API may appear only when Office finishes initializing', async () => {
  const context = { LB: { docx: {}, cleanText: value => value }, setTimeout: () => {} };
  context.Office = { HostType: { Word: 'Word' }, onReady(resolve) {
    context.Word = { run() {} };
    resolve({ host: 'Word' });
  } };
  vm.runInNewContext(source, context);
  assert.equal(await context.LB.word.available(), true);
});

test('another Office host is not treated as Word', async () => {
  const context = { LB: { docx: {}, cleanText: value => value }, setTimeout: () => {}, Word: { run() {} },
    Office: { HostType: { Word: 'Word' }, onReady(resolve) { resolve({ host: 'Excel' }); } } };
  vm.runInNewContext(source, context);
  assert.equal(await context.LB.word.available(), false);
});
