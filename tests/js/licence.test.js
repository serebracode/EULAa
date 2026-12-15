// The licence form, the checks before a build, the rights base and the sync plan.
// Runs with the built-in Node test runner: node --test tests/js/
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');

for (const name of ['lb-core', 'lb-xml', 'lb-zip', 'lb-docx', 'lb-fields', 'lb-rights', 'lb-sync', 'lb-assemble']) require(path.join(__dirname, '../../word-panel/web/lb/' + name + '.js'));
const { LB } = globalThis;
const SEED = path.join(__dirname, '../../word-panel/seed');
const read = file => new Uint8Array(fs.readFileSync(path.join(SEED, file)));
const json = file => JSON.parse(fs.readFileSync(path.join(SEED, file), 'utf8'));

const FILLED = {
  NUMBER: 'СТФ-2026-042', DATE: '2 декабря 2026 года', CITY: 'Минск', INVOICE_NUMBER: 'СФ-2026-007', INVOICE_DATE: '03.12.2026', ACT_DATE: '15.12.2026',
  FONT_NAME: 'Example Sans', LICENSEE: 'ООО «Ромашка»', LICENSEE_REPRESENTATIVE: 'директора Иванова Ивана Ивановича', LICENSEE_AUTHORITY: 'Устава',
  LICENSEE_PHONE: '+375 29 123-45-67', LICENSEE_EMAIL: 'info@example.by', LICENSEE_REQUISITES: 'УНП: 123456789\nЮридический адрес: г. Минск', LICENSEE_SIGNATORY: 'Иванов Иван Иванович',
  AMOUNT: '1200',
};

async function library() {
  const settings = json('state/settings.json');
  const catalogue = LB.rights.normalize(json('rights/catalogue.json'));
  const templates = { contract: read('templates/contract.docx'), invoice: read('templates/invoice.docx'), act: read('templates/act.docx') };
  const form = LB.fields.normalizeForm({ ...LB.fields.blankForm(settings), values: { ...LB.fields.blankForm(settings).values, ...FILLED }, rights: ['bazovaya-offline', 'veb-offline'] }, settings);
  const blocks = ids => ids.map(id => ({ item: LB.rights.find(catalogue, id), bytes: read('rights/' + LB.rights.find(catalogue, id).file) }));
  return { settings, catalogue, templates, form, blocks };
}

test('money in words follows the rules of the retained VBA, rouble forms included', () => {
  assert.equal(LB.moneyWords('21001,21', 'BYN'), 'двадцать одна тысяча один белорусский рубль 21 копейка');
  assert.equal(LB.moneyWords('0.05', 'RUB'), 'ноль российских рублей 05 копеек');
  assert.equal(LB.moneyWords('12.12', 'RUB'), 'двенадцать российских рублей 12 копеек');
  assert.equal(LB.moneyWords('2', 'BYN'), 'два белорусских рубля 00 копеек');
  assert.equal(LB.moneyWords('1200,00', 'BYN'), 'одна тысяча двести белорусских рублей 00 копеек');
  assert.equal(LB.moneyWords('1', 'BYN'), 'один белорусский рубль 00 копеек');
  assert.equal(LB.moneyWords('21', 'RUB'), 'двадцать один российский рубль 00 копеек');
  assert.equal(LB.moneyWords('1002', 'BYN'), 'одна тысяча два белорусских рубля 00 копеек');
  assert.equal(LB.moneyWords('1000000', 'BYN'), 'один миллион белорусских рублей 00 копеек');
  assert.equal(LB.moneyWords('5', 'RUB'), 'пять российских рублей 00 копеек');
  assert.match(LB.moneyWords('999999999999,99', 'RUB'), /девятьсот девяносто девять миллиардов/);
  assert.match(LB.moneyWords('999999999999,99', 'RUB'), /99 копеек/);
  assert.throws(() => LB.moneyWords('1', 'EUR'), { code: 'currency' });
  assert.deepEqual(LB.parseMoney('1.01'), { whole: '1', cents: '01' });
  assert.deepEqual(LB.parseMoney(' 100 '), { whole: '100', cents: '00' });
  assert.deepEqual(LB.parseMoney('100,5'), { whole: '100', cents: '50' });
  for (const bad of ['', '1 000', '100,123', '0123', '1,2,3', 'abc', '-5', '1000000000000', '1.', '.5', '100р', '1 200,00']) {
    assert.throws(() => LB.parseMoney(bad), { code: 'money' }, JSON.stringify(bad));
  }
});

test('dates accept the three agreed spellings and refuse the impossible ones', () => {
  const ru = '2 декабря 2016 года';
  assert.equal(LB.normalizeDate('2 декабря 2016 года').ru, ru);
  assert.equal(LB.normalizeDate('02.12.2016').ru, ru);
  assert.equal(LB.normalizeDate('2016-12-02').ru, ru);
  assert.equal(LB.normalizeDate('23.12.2026').ru, '23 декабря 2026 года');
  assert.equal(LB.normalizeDate('29.02.2024').ru, '29 февраля 2024 года');
  assert.equal(LB.normalizeDate('  2  ДЕКАБРЯ   2016  года ').iso, '2016-12-02');
  assert.equal(LB.normalizeDate('2016-12-02').iso, '2016-12-02');
  for (const bad of ['', '30 февраля 2016 года', '29.02.2023', '2 декабря', '32.12.2016', '02.13.2016', '2 декабря 2016 год', 'декабря 2016 года', '02.12.16', '2016-13-01', 'hello']) {
    assert.throws(() => LB.normalizeDate(bad, 'Дата договора'), error => error.code === 'date' && error.message.startsWith('Дата договора:'), JSON.stringify(bad));
  }
});

test('a date takes the shape its blank has in the template', () => {
  const date = LB.normalizeDate('2016-12-02');
  assert.equal(LB.formatDate(date, '«___» _______________ 20__ года'), '«2» декабря 2016 года');
  assert.equal(LB.formatDate(date, '__.__.____'), '02.12.2016');
  assert.equal(LB.formatDate(date, '__.__.2021'), '02.12.2016');
  assert.equal(LB.formatDate(date, ''), '2 декабря 2016 года');
  assert.equal(LB.formatDate(LB.normalizeDate('23.12.2026'), '«___» ____'), '«23» декабря 2026 года');
  assert.equal(LB.slug('СТФ-2026-042'), 'stf-2026-042');
  assert.equal(LB.slug('Социальные сети'), 'sotsialnye-seti');
  assert.equal(LB.slug('___'), 'type');
  assert.equal(LB.cleanText('а\u0000б\u0007в'), 'абв');
  assert.match(LB.newId(), /^[0-9a-f]{12}$/);
  assert.equal(LB.plural(1, 'a', 'b', 'c'), 'a');
  assert.equal(LB.plural(12, 'a', 'b', 'c'), 'c');
});

test('the form is built from the templates: every field once, in its section, with a kind', async () => {
  const templates = {};
  for (const role of ['contract', 'invoice', 'act']) templates[role] = LB.docx.describeTemplate(await LB.docx.open(read('templates/' + role + '.docx')));
  const model = LB.fields.model(templates, [{ title: 'Мобильные приложения', fields: [{ tag: 'LBV_DOMAIN', title: 'Домен', example: 'example.com' }, { tag: 'LBV_START', title: 'Срок с', example: '__.__.____' }] }]);
  assert.deepEqual(model.sections.map(section => section.title), ['Лицензия', 'Данные документа', 'Лицензиат', 'Лицензиар', 'Сумма', 'Дополнительные поля']);
  const byKey = Object.fromEntries(model.fields.map(field => [field.key, field]));
  assert.equal(byKey.NUMBER.count, 5, 'once in the contract, twice in the invoice, twice in the act');
  assert.deepEqual(byKey.DATE.where, ['Договор', 'Счёт', 'Акт']);
  assert.equal(byKey.DATE.kind, 'date');
  assert.equal(byKey.LICENSEE_REQUISITES.kind, 'multiline');
  assert.equal(byKey.AMOUNT.kind, 'money');
  assert.equal(byKey.AMOUNT_WORDS.kind, 'computed');
  assert.equal(byKey.LICENSOR.used, false, 'the contract names the licensor in its own text');
  assert.equal(byKey.LICENSE_SCOPE.section, 'license');
  assert.equal(byKey.DOMAIN.kind, 'text');
  assert.equal(byKey.DOMAIN.where[0], 'Мобильные приложения');
  assert.equal(byKey.START.kind, 'date', 'a blank shaped like a date is a date');
  assert.deepEqual(model.sections.find(section => section.id === 'sum').fields.map(field => field.key), ['AMOUNT', 'AMOUNT_WORDS']);
  assert.deepEqual(LB.fields.model({ contract: templates.contract }, []).fields.filter(field => field.used).length, 13);
  assert.deepEqual(LB.fields.model({}, []).sections.map(section => section.id), ['document', 'licensee', 'licensor', 'sum'], 'a licence has its fields before any template does');
});

test('values come out as the documents need them', async () => {
  const lib = await library();
  const templates = {};
  for (const role of ['contract', 'invoice', 'act']) templates[role] = LB.docx.describeTemplate(await LB.docx.open(lib.templates[role]));
  const blocks = lib.blocks(lib.form.rights);
  const fields = LB.fields.model(templates, blocks.map(block => ({ title: block.item.title, fields: [] }))).fields;
  const form = LB.fields.normalizeForm(lib.form, lib.settings);
  const resolved = LB.fields.resolve(fields, form, blocks.map(block => block.item));
  assert.equal(resolved.problems.length, 0);
  assert.equal(resolved.values.LBV_DATE, '«2» декабря 2026 года', 'the contract quotes the day');
  assert.equal(resolved.values.LBV_LICENSEE_PREAMBLE, 'ООО «Ромашка»', 'an empty preamble takes the licensee');
  assert.equal(resolved.values.LBV_AMOUNT, '1200,00');
  assert.equal(resolved.values.LBV_AMOUNT_WORDS, '(одна тысяча двести белорусских рублей 00 копеек)', 'the words close the bracket of the blank');
  assert.equal(resolved.values.LBV_LICENSE_SCOPE, 'Базовая (offline) + Веб (offline)');
  assert.equal(resolved.scope, 'Базовая (offline) + Веб (offline)');
  assert.equal(resolved.notes.length, 0);
});

test('the authority is written the way each template needs it', () => {
  const phrase = 'действующего на основании';
  assert.equal(LB.fields.authority('Устава', phrase), 'Устава');
  assert.equal(LB.fields.authority('действующего на основании Устава', phrase), 'Устава');
  assert.equal(LB.fields.authority('  Действующая на основании Доверенности № 5  ', phrase), 'Доверенности № 5');
  assert.equal(LB.fields.authority('Устава', ''), 'действующего на основании Устава');
  assert.equal(LB.fields.authority('действующего на основании Устава', ''), 'действующего на основании Устава');
  assert.equal(LB.fields.authority('', phrase), '');
});

test('an incomplete form is told what is missing, field by field', async () => {
  const lib = await library();
  const templates = { contract: LB.docx.describeTemplate(await LB.docx.open(lib.templates.contract)) };
  const fields = LB.fields.model(templates, []).fields;
  const form = LB.fields.normalizeForm({ ...LB.fields.blankForm(lib.settings), values: { DATE: '32 декабря', AMOUNT: '1 000', NUMBER: 'A', FONT_NAME: 'X', LICENSEE_PHONE: '+375' } }, lib.settings);
  const resolved = LB.fields.resolve(fields, form, [{ title: 'Веб (offline)' }]);
  const messages = resolved.problems.map(problem => problem.key + ': ' + problem.message);
  assert.ok(messages.some(message => message.startsWith('DATE: Дата договора: введите действительную дату')), messages.join(' | '));
  // A sum that cannot be written is said at the sum, once: the words are not asked for on their own.
  const sums = messages.filter(message => /^(AMOUNT|AMOUNT_WORDS):/.test(message));
  assert.equal(sums.length, 1, messages.join(' | '));
  assert.match(sums[0], /^AMOUNT: Введите сумму/);
  assert.ok(messages.includes('LICENSEE: Заполните поле «Лицензиат»'), messages.join(' | '));
  assert.ok(messages.includes('LICENSE_SCOPE: Заполните поле «Название лицензии»') === false, 'an empty name is taken from the rights');
  assert.ok(resolved.notes.some(note => note.key === 'FONT_NAME' && note.code === 'unused'), 'a value no template takes is reported as unused');
  const empty = LB.fields.resolve(fields, LB.fields.normalizeForm(null, null), []);
  assert.ok(empty.problems.some(problem => problem.key === 'LICENSEE_AUTHORITY'));
  assert.equal(empty.problems.filter(problem => problem.key === 'LICENSEE_PREAMBLE').length, 1, 'the preamble is asked for when the licensee is empty too');
  const every = {};
  for (const role of ['contract', 'invoice', 'act']) every[role] = LB.docx.describeTemplate(await LB.docx.open(read('templates/' + role + '.docx')));
  const blank = LB.fields.resolve(LB.fields.model(every, []).fields, LB.fields.normalizeForm(null, null), []).problems;
  assert.ok(blank.some(problem => problem.key === 'AMOUNT' && problem.message === 'Заполните поле «Сумма»'), 'a missing sum is asked for at the sum');
  assert.equal(blank.some(problem => ['AMOUNT_WORDS', 'LICENSE_SCOPE', 'FONT_FEATURES'].includes(problem.key)), false, blank.map(problem => problem.key).join(' | '));
  // What the program writes from the chosen rights is not asked of the user, in any template.
  for (const key of ['AMOUNT_WORDS', 'LICENSE_SCOPE', 'FONT_FEATURES']) assert.equal(fields.find(field => field.key === key).required, false, key);
  assert.equal(empty.problems.some(problem => ['AMOUNT_WORDS', 'LICENSE_SCOPE', 'FONT_FEATURES'].includes(problem.key)), false, empty.problems.map(problem => problem.key).join(' | '));
  for (const role of ['contract', 'invoice', 'act']) {
    const described = LB.docx.describeTemplate(await LB.docx.open(read('templates/' + role + '.docx')));
    for (const field of described.fields.filter(field => ['LICENSE_SCOPE', 'FONT_FEATURES'].includes(field.key))) assert.equal(field.required, false, role + ': ' + field.key);
  }
});

test('a loaded form keeps what it may and drops what it may not', () => {
  const form = LB.fields.normalizeForm({ currency: 'EUR', values: { NUMBER: ' N-1 ', 'bad key': 'x', '': 'y', CITY: 5, DATE: 'а\u0000б\r\nв' }, rights: ['a', 'a', 5, 'b'], updatedAt: '2026-12-12T10:00:00Z' }, { currency: 'BYN', city: 'Минск' });
  assert.equal(form.currency, 'BYN');
  assert.deepEqual(form.values, { NUMBER: 'N-1', CITY: '5', DATE: 'аб\nв' });
  assert.deepEqual(form.rights, ['a', 'b']);
  assert.equal(form.updatedAt, '2026-12-12T10:00:00Z');
  assert.deepEqual(LB.fields.normalizeForm(null, { currency: 'RUB', city: 'Гомель' }).values, { CITY: 'Гомель' });
  assert.deepEqual(LB.fields.normalizeForm({ currency: 'RUB', values: { NUMBER: '\u0000' } }, null).values, {});
  assert.equal(LB.fields.fieldTag('Домен', ['LBV_NUMBER']), 'LBV_DOMEN');
  assert.equal(LB.fields.fieldTag('Домен', ['LBV_DOMEN']), 'LBV_DOMEN_2');
  assert.equal(LB.fields.fieldTag('Место статьи 3', ['LBV_MESTO_STATI_3']), 'LBV_MESTO_STATI_3_2');
  assert.equal(LB.fields.fieldTag('RIGHTS_ARTICLE_3', []), 'LBV_RIGHTS_ARTICLE_3', 'a field never shares the zone tag: the prefixes differ');
  assert.equal(LB.docx.ZONE.startsWith('LBV_'), false);
});

test('the catalogue survives a round trip and changes only where asked', () => {
  const original = json('rights/catalogue.json');
  const catalogue = LB.rights.normalize(original);
  assert.equal(LB.rights.normalize(catalogue).types.length, 16);
  assert.equal(LB.rights.active(catalogue).length, 16);
  const added = LB.rights.add(catalogue, { title: '  Мобильные приложения ' });
  assert.equal(added.item.id, 'mobilnye-prilozheniya');
  assert.equal(added.item.order, 170);
  assert.equal(catalogue.types.length, 16, 'the given catalogue is left as it was');
  const sameName = LB.rights.add(added.catalogue, { title: 'Мобильные приложения' });
  assert.equal(sameName.item.id, 'mobilnye-prilozheniya-2');
  const renamed = LB.rights.rename(added.catalogue, added.item.id, 'Приложения');
  assert.equal(LB.rights.find(renamed, added.item.id).title, 'Приложения');
  assert.equal(LB.rights.find(renamed, added.item.id).version, 2);
  const archived = LB.rights.archive(renamed, 'veb-offline', true);
  assert.equal(LB.rights.active(archived).length, 16);
  assert.equal(LB.rights.active(LB.rights.archive(archived, 'veb-offline', true)).length, 16, 'archiving twice changes nothing');
  assert.equal(LB.rights.active(LB.rights.archive(archived, 'veb-offline', false)).length, 17);
  const moved = LB.rights.move(LB.rights.move(catalogue, 'testovaya-online', 'bazovaya-offline'), 'logotip-online', null);
  assert.deepEqual(LB.rights.active(moved).map(item => [item.id, item.order]).slice(0, 2), [['testovaya-online', 10], ['bazovaya-offline', 20]]);
  assert.equal(LB.rights.active(moved).at(-1).id, 'logotip-online');
  assert.deepEqual(LB.rights.active(moved).map(item => item.order), LB.rights.active(moved).map((item, index) => (index + 1) * 10));
  const picked = LB.rights.selection(moved, ['veb-offline', 'veb-offline', 'nope']);
  assert.deepEqual(picked.blocks.map(item => item.id), ['veb-offline']);
  assert.deepEqual(picked.duplicates.map(item => item.id), ['veb-offline']);
  assert.deepEqual(picked.missing, ['nope']);
  assert.equal(LB.rights.selection(archived, ['veb-offline']).archived.length, 1);
  assert.equal(LB.rights.setList(catalogue, 'veb-offline', 'article').types.find(item => item.id === 'veb-offline').list, 'article');
  assert.deepEqual(LB.rights.blockMetadata(added.item), { schema: 'licensebuilder/metadata/1', kind: 'rights-block', title: 'Мобильные приложения', source: null });
  assert.throws(() => LB.rights.normalize({ schema: 'licensebuilder/rights/2', types: [] }), { code: 'catalogue' });
  assert.throws(() => LB.rights.normalize({ ...original, types: original.types.concat(original.types[0]) }), { code: 'catalogue' });
  assert.throws(() => LB.rights.normalize({ ...original, types: [{ ...original.types[0], id: 'Bad Id' }] }), { code: 'catalogue' });
  assert.throws(() => LB.rights.rename(catalogue, 'nope', 'x'), { code: 'catalogue' });
  assert.throws(() => LB.rights.rename(catalogue, 'veb-offline', '  '), { code: 'catalogue' });
  assert.throws(() => LB.rights.add(catalogue, { title: '' }), { code: 'catalogue' });
});

test('sync compares three sides and never decides a conflict by itself', () => {
  const a = 'a'.repeat(40), b = 'b'.repeat(40), c = 'c'.repeat(40);
  let plan = LB.sync.plan({ base: {}, local: { 'rights/a.docx': a }, remote: {}, everSynced: false });
  assert.equal(plan.status, 'local');
  assert.deepEqual(plan.changes.map(change => change.action), ['upload']);
  // Changed on both sides: a conflict. Untouched here: a download. Deleted here: a deletion there.
  plan = LB.sync.plan({ base: { 'rights/a.docx': a, 'rights/b.docx': b, 'rights/gone.docx': c, 'output/x.docx': a }, local: { 'rights/a.docx': b, 'rights/b.docx': b }, remote: { 'rights/a.docx': c, 'rights/b.docx': c, 'rights/gone.docx': c } });
  assert.equal(plan.status, 'conflict');
  assert.deepEqual(plan.conflicts.map(conflict => conflict.path), ['rights/a.docx']);
  assert.deepEqual(plan.changes.map(change => [change.path, change.action]), [['rights/b.docx', 'download'], ['rights/gone.docx', 'remove-remote']]);
  assert.equal(LB.sync.plan({ base: {}, local: {}, remote: {}, everSynced: true }).status, 'synced');
  assert.equal(LB.sync.plan({ base: { 'rights/a.docx': a }, local: { 'rights/a.docx': b }, remote: { 'rights/a.docx': a }, everSynced: true }).status, 'changed');
  assert.equal(LB.sync.plan({ base: {}, local: { 'rights/a.docx': a }, remote: { 'rights/a.docx': a }, everSynced: false }).status, 'synced', 'the same file on both sides needs nothing');
  assert.equal(LB.sync.plan({ base: { 'rights/a.docx': a }, local: {}, remote: { 'rights/a.docx': a }, everSynced: true }).changes[0].action, 'remove-remote');
  assert.equal(LB.sync.plan({ base: { 'rights/a.docx': a }, local: { 'rights/a.docx': a }, remote: {}, everSynced: true }).changes[0].action, 'remove-local');
  assert.equal(LB.sync.plan({ base: {}, local: {}, remote: { 'state/settings.json': a }, everSynced: false }).status, 'changed');
  // A file changed here and deleted there, or the other way round, is a conflict too.
  assert.equal(LB.sync.plan({ base: { 'rights/a.docx': a }, local: { 'rights/a.docx': b }, remote: {} }).conflicts.length, 1);
  assert.equal(LB.sync.plan({ base: { 'rights/a.docx': a }, local: {}, remote: { 'rights/a.docx': b } }).conflicts.length, 1);
  assert.equal(LB.sync.inScope('output/2026/x.docx'), false);
  assert.equal(LB.sync.inScope('rights/.DS_Store'), false);
  assert.equal(LB.sync.inScope('templates/contract.docx'), true);
  assert.equal(LB.sync.inScope('cards/current.docx'), false);
});

test('a conflict is settled only by a choice, and the base follows what was applied', () => {
  const a = 'a'.repeat(40), b = 'b'.repeat(40), c = 'c'.repeat(40);
  const plan = LB.sync.plan({ base: { 'rights/a.docx': a, 'rights/b.docx': a }, local: { 'rights/a.docx': b, 'rights/b.docx': b }, remote: { 'rights/a.docx': c, 'rights/b.docx': c } });
  const open = LB.sync.resolve(plan, {});
  assert.equal(open.status, 'conflict');
  assert.equal(open.conflicts.length, 2);
  const settled = LB.sync.resolve(plan, { 'rights/a.docx': 'local', 'rights/b.docx': 'remote' });
  assert.equal(settled.status, 'changed');
  assert.equal(settled.conflicts.length, 0);
  assert.deepEqual(settled.changes.map(change => change.action), ['upload', 'download']);
  const base = LB.sync.nextBase({ stale: a }, settled.changes);
  assert.deepEqual(base, { 'rights/a.docx': b, 'rights/b.docx': c });
  assert.deepEqual(LB.sync.nextBase({ 'rights/x.docx': a }, [{ path: 'rights/x.docx', action: 'remove-local' }]), {});
  assert.equal(LB.sync.summary(settled), 'Отправить: 1, скачать: 1');
  assert.equal(LB.sync.summary(plan), 'Конфликтов: 2');
  assert.equal(LB.sync.summary({ changes: [], conflicts: [] }), 'Изменений нет');
});

test('the sync target keeps documents away from the program and from the main branch', () => {
  assert.deepEqual(LB.sync.targetProblems({ repo: 'serebracode/ST-Licenses-Archive', branch: 'codex/word-library' }), []);
  assert.deepEqual(LB.sync.targetProblems({ repo: 'https://github.com/serebracode/ST-Licenses-Archive.git/', branch: 'data' }), []);
  assert.deepEqual(LB.sync.normalizeTarget({ repo: 'https://github.com/serebracode/ST-Licenses-Archive.git/' }), { repo: 'serebracode/ST-Licenses-Archive', branch: '' });
  const messages = problems => LB.sync.targetProblems(problems).join(' | ');
  assert.match(messages({ repo: 'serebracode/licensebuilder', branch: 'x' }), /Репозиторий с программой/);
  assert.match(messages({ repo: 'serebracode/ST-Licenses-Archive', branch: 'main' }), /Основная ветка запрещена/);
  assert.match(messages({ repo: 'serebracode/ST-Licenses-Archive', branch: 'MASTER' }), /Основная ветка запрещена/);
  assert.match(messages({ repo: 'serebracode/ST-Licenses-Archive', branch: 'ref refs/heads/x' }), /Недопустимые символы/i);
  assert.match(messages({ repo: '', branch: '' }), /в виде владелец\/имя/);
  assert.match(messages({ repo: '', branch: '' }), /отдельную ветку/);
  assert.deepEqual(LB.sync.normalizeState(null), { schema: 'licensebuilder/sync/1', base: {}, lastSync: null, lastResult: null });
  assert.deepEqual(LB.sync.normalizeState({ base: { 'rights/a.docx': 'a'.repeat(40), 'output/x': 'a'.repeat(40), 'rights/b.docx': 'nope' }, lastSync: 5 }), { schema: 'licensebuilder/sync/1', base: { 'rights/a.docx': 'a'.repeat(40) }, lastSync: null, lastResult: null });
});

test('a file is named on GitHub by the SHA-1 of its git blob', async () => {
  // Fixed by git itself: for each value, `printf '%s' "<value>" | git hash-object --stdin`.
  assert.equal(await LB.sync.blobSha('hello'), 'b6fc4c620b67d95f953a5c1c1230aaab5db5a1b0');
  assert.equal(await LB.sync.blobSha(''), 'e69de29bb2d1d6434b8b29ae775ad8c2e48c5391');
  assert.equal(await LB.sync.blobSha(new Uint8Array([104, 105])), '32f95c0d1244a78b2be1bab8de17906fabb2c4a8');
  assert.equal(await LB.sync.blobSha(new Uint8Array([104, 105])), await LB.sync.blobSha('hi'));
});

async function plainBlock(text) {
  const document = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${text ? `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>` : ''}<w:sectPr/></w:body></w:document>`;
  return LB.zip.writeZip(new Map([['[Content_Types].xml', LB.zip.encodeText('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>')], ['word/document.xml', LB.zip.encodeText(document)]]));
}

test('the licence assembles only when nothing is wrong, and says what is', async () => {
  const lib = await library();
  const empty = await plainBlock('');
  const good = await LB.assemble.run({ templates: lib.templates, blocks: lib.blocks(['bazovaya-offline', 'veb-offline']), form: lib.form, settings: lib.settings });
  assert.equal(good.ok, true, good.errors.map(error => error.message).join(' | '));
  assert.deepEqual(good.documents.map(document => document.role), ['contract', 'invoice', 'act']);
  assert.deepEqual(good.documents.map(document => document.file), ['contract.docx', 'invoice.docx', 'act.docx']);
  assert.equal(good.review.scope, 'Базовая (offline) + Веб (offline)');
  assert.equal(good.review.total.amount, '1200,00');
  assert.equal(good.review.total.words, 'одна тысяча двести белорусских рублей 00 копеек');
  assert.deepEqual(good.review.rights, ['Базовая (offline)', 'Веб (offline)']);
  assert.equal(good.review.fields.find(field => field.label === 'Основание полномочий').value, 'Устава');
  assert.equal(good.review.documents[0].blocks, 2);
  assert.match(good.folder, /^2026-\d\d-\d\d stf-2026-042$/);
  assert.deepEqual(good.warnings, []);
  assert.ok(good.documents.every(document => document.bytes.length > 10000));
  const texts = good.documents.map(document => document.text);
  assert.ok(texts[0].includes('«ЛИЦЕНЗИЯ «Базовая (offline) + Веб (offline)»'), 'the licence is named after the rights');
  assert.ok(texts.every(text => text.includes('СТФ-2026-042')), 'one contract number in all three documents');
  assert.ok(texts[1].includes('Счет №СФ-2026-007'), 'the invoice carries its own number');
  // The same date follows the blank of each document: quoted in the contract, dotted in its papers.
  assert.ok(texts[0].includes('«2» декабря 2026 года') && !texts[0].includes('02.12.2026'), texts[0].slice(0, 120));
  assert.ok(texts[1].includes('№СТФ-2026-042 от 02.12.2026') && texts[2].includes('№СТФ-2026-042 от 02.12.2026'), 'dotted in the invoice and the act');
  assert.ok(!texts[1].includes('декабря 2026 года') && !texts[2].includes('декабря 2026 года'), 'no long date in the invoice or the act');

  // Every override is a fault the checks have to name before a single document is built.
  const base = { templates: lib.templates, blocks: lib.blocks(['bazovaya-offline']), form: lib.form, settings: lib.settings };
  const fault = async (change, code) => {
    const input = { ...base, ...change };
    input.form = LB.fields.normalizeForm(input.form, lib.settings);
    const result = await LB.assemble.run(input);
    assert.equal(result.ok, false, code);
    assert.ok(result.errors.some(error => error.code === code), `${code}: ${result.errors.map(error => error.code + ' ' + error.message).join(' | ')}`);
    assert.equal(result.documents.length, 0, code + ': nothing is built');
    return result;
  };
  await fault({ form: { ...lib.form, values: { ...FILLED, LICENSEE: '' } } }, 'field');
  await fault({ form: { ...lib.form, values: { ...FILLED, DATE: 'вчера' } } }, 'field');
  await fault({ form: { ...lib.form, values: { ...FILLED, AMOUNT: '1 200' } } }, 'field');
  // A loaded form corrects its currency; the check still stands guard over one that is handed in.
  const foreign = await LB.assemble.run({ ...base, form: { ...lib.form, currency: 'EUR' } });
  assert.ok(foreign.errors.some(error => error.code === 'currency') && foreign.errors.some(error => /Сумма: Поддерживаются валюты/.test(error.message)), foreign.errors.map(error => error.message).join(' | '));
  assert.equal(LB.fields.normalizeForm({ ...lib.form, currency: 'EUR' }, lib.settings).currency, 'BYN');
  await fault({ form: { ...lib.form, rights: [] }, blocks: [] }, 'rights');
  await fault({ form: { ...lib.form, rights: ['veb-offline', 'veb-offline'] }, blocks: lib.blocks(['veb-offline', 'veb-offline']) }, 'duplicate');
  await fault({ form: { ...lib.form, rights: ['empty'] }, blocks: [{ item: { id: 'empty', title: 'Пустой блок', archived: false }, bytes: empty }] }, 'empty-block');
  await fault({ blocks: [{ item: { ...LB.rights.find(lib.catalogue, 'bazovaya-offline'), archived: true }, bytes: read('rights/bazovaya-offline.docx') }] }, 'archived');
  await fault({ blocks: lib.blocks(['veb-offline', 'veb-offline']) }, 'duplicate');
  await fault({ templates: { invoice: lib.templates.invoice } }, 'template');
  await fault({ templates: {} }, 'template');
  const zoneless = await LB.docx.open(lib.templates.contract);
  const zone = LB.docx.controls(zoneless.doc).find(control => control.tag === LB.docx.ZONE);
  X.detach(zone.sdt);
  zoneless.touch('word/document.xml');
  await fault({ templates: { ...lib.templates, contract: await LB.zip.writeZip(zoneless.entries()) }, blocks: [] }, 'zone');
  assert.equal(LB.assemble.folderName({ values: { NUMBER: 'АБ-12' } }, new Date(2026, 11, 2, 9, 5)), '2026-12-02 ab-12');
  assert.equal(LB.assemble.folderName({ values: {} }, new Date(2026, 0, 2, 9, 5)), '2026-01-02 без номера-0905');
});

test('a template that leaves a blank behind is caught after the build', async () => {
  const lib = await library();
  // A blank no field covers: the build cannot know about it, the check of its result can.
  const template = await LB.docx.open(lib.templates.contract);
  const body = X.first(template.doc, 'w:document', 'w:body');
  X.insertBefore(body, X.parse('<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r><w:t>Примечание: ________</w:t></w:r></w:p>').children[0], X.first(body, 'w:sectPr'));
  template.touch('word/document.xml');
  const result = await LB.assemble.run({ templates: { ...lib.templates, contract: await LB.zip.writeZip(template.entries()) }, blocks: lib.blocks(['bazovaya-offline']), form: lib.form, settings: lib.settings });
  assert.equal(result.ok, false);
  assert.ok(result.errors.some(error => error.code === 'blanks' && error.message.startsWith('Договор: остались незаполненные прочерки')), result.errors.map(error => error.message).join(' | '));
});

test('a template that is missing is warned about, and the rest is still built', async () => {
  const lib = await library();
  const result = await LB.assemble.run({ templates: { contract: lib.templates.contract, invoice: lib.templates.invoice }, blocks: lib.blocks(['bazovaya-offline']), form: lib.form, settings: lib.settings });
  assert.equal(result.ok, true, result.errors.map(error => error.message).join(' | '));
  assert.deepEqual(result.documents.map(document => document.role), ['contract', 'invoice']);
  assert.deepEqual(result.warnings.map(warning => warning.code), ['unused', 'no-template']);
  assert.match(result.warnings[0].message, /«Дата акта»/);
});

test('a block of another kind is reported as renumbered, and a hand-made zone as unnumbered', async () => {
  const lib = await library();
  const added = LB.rights.add(lib.catalogue, { title: 'Мобильные приложения' });
  const form = LB.fields.normalizeForm({ ...lib.form, rights: ['veb-offline', added.item.id] }, lib.settings);
  const result = await LB.assemble.run({ templates: lib.templates, blocks: [...lib.blocks(['veb-offline']), { item: added.item, bytes: await plainBlock('Лицензиат вправе использовать Шрифт в мобильных приложениях.') }], form, settings: lib.settings });
  assert.equal(result.ok, true, result.errors.map(error => error.message).join(' | '));
  assert.deepEqual(result.warnings.map(warning => warning.code), ['renumbered']);
  assert.match(result.warnings[0].message, /Мобильные приложения/);
  assert.ok(result.documents[0].text.includes('Лицензиат вправе использовать Шрифт в мобильных приложениях.'));

  const template = await LB.docx.open(lib.templates.contract);
  const zone = LB.docx.controls(template.doc).find(control => control.tag === LB.docx.ZONE);
  for (const paragraph of zone.paragraphs.slice(1)) X.detach(paragraph);
  X.detach(X.first(zone.paragraphs[0], 'w:pPr', 'w:numPr'));
  template.touch('word/document.xml');
  const flat = await LB.assemble.run({ templates: { ...lib.templates, contract: await LB.zip.writeZip(template.entries()) }, blocks: [{ item: added.item, bytes: await plainBlock('Свой пункт.') }], form: { ...form, rights: [added.item.id] }, settings: lib.settings });
  assert.equal(flat.ok, true, flat.errors.map(error => error.message).join(' | '));
  assert.deepEqual(flat.warnings.map(warning => warning.code), ['zone-list']);
});

test('another currency in a template that names BYN in its own text is pointed out', async () => {
  const lib = await library();
  const form = LB.fields.normalizeForm({ ...lib.form, currency: 'RUB' }, lib.settings);
  const result = await LB.assemble.run({ templates: lib.templates, blocks: lib.blocks(['bazovaya-offline']), form, settings: lib.settings });
  assert.equal(result.ok, true, result.errors.map(error => error.message).join(' | '));
  // The templates themselves name no currency; the licensor's bank account in BYN does.
  assert.ok(result.warnings.some(warning => warning.code === 'currency-mention' && warning.message.startsWith('Реквизиты лицензиара')), result.warnings.map(warning => warning.message).join(' | '));
  assert.equal(result.review.total.words, 'одна тысяча двести российских рублей 00 копеек');
  const byn = await LB.assemble.run({ templates: lib.templates, blocks: lib.blocks(['bazovaya-offline']), form: lib.form, settings: lib.settings });
  assert.deepEqual(byn.warnings, []);
  assert.match(result.documents[1].text, /1200,00\u202c? \(одна тысяча двести российских рублей 00 копеек\)\./);
});

test('a zero sum is built, with a warning', async () => {
  const lib = await library();
  const form = LB.fields.normalizeForm({ ...lib.form, values: { ...FILLED, AMOUNT: '0,00' } }, lib.settings);
  const result = await LB.assemble.run({ templates: lib.templates, blocks: lib.blocks(['bazovaya-offline']), form, settings: lib.settings });
  assert.equal(result.ok, true);
  assert.deepEqual(result.warnings.map(warning => warning.code), ['zero']);
});

const X = LB.xml;
