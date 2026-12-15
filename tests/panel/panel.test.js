// The pane of License Builder in headless Chrome: the page as Word loads it, the real helper
// over HTTPS with its content security policy, a library of its own — and Word imitated
// (word-mock.js). What is proved here is the pane; Word itself is tried by tests/word_smoke.py.
//
// Runs with the built-in Node test runner: node --test tests/panel/
const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { stage, SEED, SHOTS, TOKEN, sha } = require('./stage.js');

for (const name of ['lb-core', 'lb-xml', 'lb-zip', 'lb-docx', 'lb-fields', 'lb-rights', 'lb-sync', 'lb-assemble', 'lb-edit']) require(path.join(__dirname, '../../word-panel/web/lb/' + name + '.js'));
const { LB } = globalThis;
const X = LB.xml;
const read = file => new Uint8Array(fs.readFileSync(path.join(SEED, file)));
const bytes = file => new Uint8Array(fs.readFileSync(file));
const json = file => JSON.parse(fs.readFileSync(file, 'utf8'));
const textOf = async file => X.textOf((await LB.docx.open(bytes(file))).doc, true);
const describe = async file => LB.docx.describeTemplate(await LB.docx.open(bytes(file)));

// A starter template with every tag taken off: what a document of the user looks like.
async function unmarked(role) {
  const pkg = await LB.docx.open(read('templates/' + role + '.docx'));
  for (const tag of new Set(LB.docx.controls(pkg.doc).map(control => control.tag))) LB.edit.removeTag(pkg, tag);
  return LB.edit.save(pkg);
}

test('the pane in a browser, with Word imitated', async t => {
  const s = await stage(t);

  await t.test('it starts from the library with the licence form', async () => {
    await s.page();
    const state = await s.snapshot();
    assert.equal(state.tab, 'licence');
    assert.equal(state.inWord, true, 'the imitation is taken for Word');
    assert.deepEqual(state.view.sections.slice(0, 5), ['Лицензия', 'Данные документа', 'Лицензиат', 'Лицензиар', 'Сумма'], 'the sections the form is made of');
    assert.equal(await s.evaluate('document.getElementById("foot-sync").textContent'), 'Не настроено');
    assert.equal(await s.evaluate('document.getElementById("selftest").hidden'), true, 'the self-check is closed while the library does not open it');
    assert.match(await s.evaluate('document.getElementById("f-CITY").value'), /^Минск$/, 'the city comes from the settings');
    assert.equal((await s.snapshot()).view.verdict.ok, false, 'an empty form is not built');
    assert.equal(await s.evaluate('document.querySelectorAll("#view [aria-invalid]").length'), 0, 'nothing is called wrong before the user has typed or asked');
    // Asking to build with an empty form leads to the checks, never to a build.
    await s.act({ do: 'click', selector: '[data-action="prepare"]' });
    assert.equal(await s.evaluate('!!document.querySelector("[data-action=\\"build\\"]")'), false);
    assert.ok(await s.evaluate('document.querySelectorAll("#check .issue").length') >= 10);
    assert.ok(await s.evaluate('document.querySelectorAll("#view [aria-invalid]").length') >= 10, 'after asking, what is missing is marked');
    assert.deepEqual(s.log.exceptions, []);
    assert.deepEqual(s.log.console, []);
    assert.ok(s.log.requests.every(url => url.startsWith(s.origin)), 'nothing is asked of any other computer');
  });

  await t.test('Word language, manual override, hints and form values', async () => {
    const change = language => s.evaluate(`(() => {
      const menu = document.getElementById('language');
      menu.value = "${language}";
      menu.dispatchEvent(new Event('change', { bubbles: true }));
      return document.documentElement.lang;
    })()`);
    assert.equal(await s.evaluate('document.documentElement.lang'), 'ru');
    assert.equal(await change('en'), 'en');
    assert.equal(await s.evaluate('document.querySelector("#tab-rights").textContent'), 'Rights');
    assert.equal(await s.evaluate('document.querySelector("#f-CITY").value'), 'Минск');
    assert.equal(await s.evaluate('document.querySelector("#view .hint").click(); document.getElementById("hint-popup").hidden'), false);
    assert.match(await s.evaluate('document.getElementById("hint-popup").textContent'), /DOCX/);
    await s.page({ width: 320 });
    assert.equal(await s.evaluate('document.documentElement.lang'), 'en');
    assert.equal(await s.evaluate('document.documentElement.scrollWidth <= innerWidth'), true);
    assert.equal(await change('auto'), 'ru');
  });

  await t.test('a licence is filled in, checked and built into one DOCX', async () => {
    const fill = {
      NUMBER: 'СТФ-2026-042', DATE: '2 декабря 2026 года', FONT_NAME: 'Example Sans', LICENSEE: 'ООО «Ромашка»',
      LICENSEE_REPRESENTATIVE: 'директора Иванова Ивана Ивановича', LICENSEE_AUTHORITY: 'Устава',
      LICENSEE_PHONE: '+375 29 123-45-67', LICENSEE_EMAIL: 'info@example.by', LICENSEE_REQUISITES: 'УНП: 123456789\nЮридический адрес: г. Минск, пр. Независимости, 1',
      LICENSEE_SIGNATORY: 'Иванов Иван Иванович', AMOUNT: '1200,5', INVOICE_NUMBER: 'СФ-2026-007', INVOICE_DATE: '03.12.2026', ACT_DATE: '15.12.2026',
    };
    for (const [key, value] of Object.entries(fill)) await s.run({ do: 'set', selector: '#f-' + key, value });
    await s.act({ do: 'check', selector: '#r-bazovaya-offline', value: true });
    await s.act({ do: 'check', selector: '#r-veb-offline', value: true });
    await s.run({ do: 'settle' });
    let state = await s.snapshot();
    assert.equal(state.view.verdict.ok, true, JSON.stringify(state.view.verdict));
    assert.deepEqual(state.view.verdict.errors, []);
    assert.deepEqual(state.view.form.rights, ['bazovaya-offline', 'veb-offline'], 'the order of the marks is the order in article 3');
    assert.equal(await s.evaluate('document.getElementById("f-AMOUNT_WORDS").textContent'), 'одна тысяча двести белорусских рублей 50 копеек');
    assert.match(await s.evaluate('document.getElementById("bar").textContent'), /^Готово к сборке\s*Собрать$/);
    // The order of the rights is changed from the form.
    await s.act({ do: 'click', selector: '[data-action="right-down"][data-id="bazovaya-offline"]' });
    assert.deepEqual((await s.snapshot()).view.form.rights, ['veb-offline', 'bazovaya-offline']);
    await s.act({ do: 'click', selector: '[data-action="right-up"][data-id="bazovaya-offline"]' });

    // The review comes before anything is written.
    await s.act({ do: 'click', selector: '[data-action="prepare"]' });
    const review = await s.evaluate('document.querySelector("#build .review").innerText');
    assert.match(review, /Договор/);
    assert.match(review, /1200,50 BYN/);
    assert.match(review, /Базовая \(offline\)/);
    assert.match(review, /Веб \(offline\)/);
    assert.match(review, /одна тысяча двести белорусских рублей 50 копеек/);
    assert.match(review, /stf-2026-042/, 'the folder carries the number of the contract');
    assert.equal(fs.readdirSync(path.join(s.library, 'output')).length, 0, 'nothing is written before «Собрать документы»');

    await s.act({ do: 'click', selector: '[data-action="build"]' });
    await s.until('!!LBPanel.state.built', 'the build');
    const folders = fs.readdirSync(path.join(s.library, 'output'));
    assert.deepEqual(folders, [folders[0]]);
    assert.match(folders[0], /^\d{4}-\d\d-\d\d stf-2026-042$/);
    const folder = path.join(s.library, 'output', folders[0]);
    // macOS keeps a name decomposed on disk; the pane composes it as one character.
    const names = files => files.map(name => name.normalize('NFC')).sort();
    assert.deepEqual(names(fs.readdirSync(folder)), ['Договор СТФ-2026-042.docx']);
    const contract = await textOf(path.join(folder, 'Договор СТФ-2026-042.docx'));
    // The date takes the shape of the blank of each document.
    for (const expected of ['СТФ-2026-042', '«2» декабря 2026 года', 'ООО «Ромашка»', 'действующего на основании Устава']) assert.ok(contract.includes(expected), 'the contract says ' + expected);
    // Article 3 holds the rights in the order chosen in the form: the basic one, then the web one.
    const opening = async block => (await LB.docx.describeBlock(await LB.docx.open(read('rights/' + block + '.docx')))).text.slice(0, 50);
    const [basic, web] = [await opening('bazovaya-offline'), await opening('veb-offline')];
    assert.ok(contract.indexOf(basic) >= 0 && contract.indexOf(web) > contract.indexOf(basic), 'article 3 holds the rights in the order chosen: ' + JSON.stringify([basic, web]));
    // The paragraphs are items of one list at one level: Word numbers them 3.1, 3.2 … itself.
    const itemOf = paragraph => { const item = X.first(paragraph, 'w:pPr', 'w:numPr'); return X.attr(X.first(item, 'w:numId'), 'w:val') + '/' + X.attr(X.first(item, 'w:ilvl'), 'w:val'); };
    const zone = await LB.docx.controls((await LB.docx.open(bytes(path.join(folder, 'Договор СТФ-2026-042.docx')))).doc).find(control => control.tag === LB.docx.ZONE);
    assert.deepEqual([...new Set(zone.paragraphs.map(itemOf))], ['4/1']);
    const paragraphsOf = async block => (await LB.docx.describeBlock(await LB.docx.open(read('rights/' + block + '.docx')))).paragraphs;
    assert.equal(zone.paragraphs.length, (await paragraphsOf('bazovaya-offline')) + (await paragraphsOf('veb-offline')), 'article 3 holds the paragraphs of the chosen blocks and nothing else');
    const doc = (await LB.docx.open(bytes(path.join(folder, 'Договор СТФ-2026-042.docx')))).doc;
    const sections = [''];
    for (const node of X.children(X.first(doc, 'w:document', 'w:body'))) {
      sections[sections.length - 1] += X.textOf(node, true);
      if (X.first(node, 'w:pPr', 'w:sectPr')) sections.push('');
    }
    assert.equal(sections.length, 3);
    const feeTables = X.findAll(doc, node => node.name === 'w:tbl' && X.textOf(node).includes('вознаграждения'));
    assert.equal(feeTables.length, 2);
    for (const table of feeTables) {
      const grid = X.children(X.first(table, 'w:tblGrid'), 'w:gridCol');
      assert.deepEqual(grid.map(col => X.attr(col, 'w:w')), ['421', '2693', '3637', '2600']);
    }
    const [, invoice, act] = sections;
    for (const expected of ['03.12.2026', 'СФ-2026-007', 'СТФ-2026-042']) assert.ok(invoice.includes(expected), 'the invoice says ' + expected);
    // The sum in digits and in words is where the templates have it: the invoice and the act.
    assert.match(act, /15\.12\.2026/);
    for (const [title, text] of [['invoice', invoice], ['act', act]]) {
      assert.ok(text.includes('1200,50'), title + ' says the sum in digits');
      assert.ok(text.includes('одна тысяча двести белорусских рублей 50 копеек'), title + ' says the sum in words');
    }
    for (const name of fs.readdirSync(folder)) {
      const pkg = await LB.docx.open(bytes(path.join(folder, name)));
      assert.deepEqual(LB.docx.scan(pkg.doc).blanks, [], name + ' has no blank left');
      assert.deepEqual(LB.docx.scan(pkg.doc).markers, [], name + ' has no technical marker');
      assert.equal([...pkg.names()].some(part => part.startsWith('word/webextensions')), false, name + ' carries no add-in reference');
    }
    // The main text is 11 points.
    const sizes = new Set(X.findAll((await LB.docx.open(bytes(path.join(folder, 'Договор СТФ-2026-042.docx')))).doc, node => node.name === 'w:sz').map(node => X.attr(node, 'w:val')));
    assert.deepEqual([...sizes], ['22']);
    state = await s.snapshot();
    assert.deepEqual(state.view.built.documents, ['Договор', 'Счёт', 'Акт']);
    assert.equal(state.notice.kind, 'success');
    // The helper started by a script only writes the documents: the pane does not say they were opened.
    assert.equal(state.view.built.opened, false);
    assert.doesNotMatch(state.notice.message, /открыт в Word/);
    // Built again as it is, a document is the same file: nothing is put beside it.
    assert.deepEqual(names(fs.readdirSync(folder)), ['Договор СТФ-2026-042.docx']);
    // Built again with other rights, the documents that change keep their earlier version beside them.
    await s.act({ do: 'check', selector: '#r-veb-offline', value: false });
    await s.act({ do: 'click', selector: '[data-action="prepare"]' });
    await s.act({ do: 'click', selector: '[data-action="build"]' });
    const again = names(fs.readdirSync(folder));
    assert.deepEqual(again.filter(name => !name.includes('предыдущая версия')), ['Договор СТФ-2026-042.docx']);
    assert.equal(again.filter(name => name.includes('предыдущая версия 2')).length, 1, again.join(' | '));
    assert.equal((await textOf(path.join(folder, 'Договор СТФ-2026-042.docx'))).includes(web), false, 'the new contract has only the rights chosen now');
    const earlier = again.find(name => name.startsWith('Договор') && name.includes('предыдущая версия'));
    assert.ok((await textOf(path.join(folder, earlier))).includes(web), 'the earlier version still has them');
    // The form stays on this computer for the next time; it is not part of the library GitHub sees.
    assert.equal(json(path.join(s.library, 'state/form.json')).values.NUMBER, 'СТФ-2026-042');
    assert.equal(LB.sync.inScope('state/form.json'), false);
  });

  await t.test('fields and the place of article 3 are marked in the open document', async () => {
    await s.open(await unmarked('contract'), 'file:///Users/test/Документы/Договор.docx');
    await s.act({ do: 'tab', name: 'template' });
    let state = await s.snapshot();
    assert.deepEqual([state.view.document.fields.length, state.view.document.zone, state.view.document.role], [0, false, 'contract']);
    assert.equal(await s.evaluate('document.getElementById("save-summary").textContent'), 'Полей: 0 · место статьи 3: нет · шаблон договора в библиотеке будет заменён.');
    // Every pane of the helper polls the bridge: a command that names another document is refused here.
    assert.equal((await s.snapshot()).document, 'Договор.docx');
    await assert.rejects(s.run({ do: 'click', selector: '[data-action="refresh"]', document: 'Другой.docx' }), /адресована документу/);
    await s.act({ do: 'click', selector: '[data-action="refresh"]', document: 'Договор.docx' });

    // A field is made from the selection and named as the form names it.
    await s.select({ in: 'ЛИЦЕНЗИОННЫЙ ДОГОВОР', find: '__' });
    await s.act({ do: 'click', selector: '[data-action="refresh"]' });
    assert.match((await s.snapshot()).view.document.selection, /^__$/);
    await s.act({ do: 'click', selector: '[data-action="make-field"]' });
    let dialog = (await s.snapshot()).dialog;
    assert.deepEqual([dialog.title, dialog.fields.length], ['Новое поле', 1], 'the dialog asks one thing: the name of the field');
    await s.act({ do: 'set', selector: '#d-title', value: 'Номер договора' });
    await s.act({ do: 'click', selector: '#dialog .primary' });
    state = await s.snapshot();
    assert.deepEqual(state.view.document.fields, [{ title: 'Номер договора', tag: 'LBV_NUMBER', count: 1 }], JSON.stringify([state.notice, state.dialog]));
    await s.select({ in: 'от Лицензиата', find: '___________' });
    await s.act({ do: 'click', selector: '[data-action="make-field"]' });
    await s.act({ do: 'set', selector: '#d-title', value: 'Телефон лицензиата' });
    await s.act({ do: 'click', selector: '#dialog .primary' });
    state = await s.snapshot();
    assert.deepEqual(state.view.document.fields.map(entry => [entry.title, entry.tag]), [['Номер договора', 'LBV_NUMBER'], ['Телефон лицензиата', 'LBV_LICENSEE_PHONE']]);

    // A name that is already there links instead of making a second field.
    await s.select({ in: 'г. Минск', find: '«___»' });
    await s.act({ do: 'click', selector: '[data-action="make-field"]' });
    await s.act({ do: 'set', selector: '#d-title', value: 'номер договора' });
    await s.act({ do: 'click', selector: '#dialog .primary' });
    dialog = (await s.snapshot()).dialog;
    assert.match(dialog.title, /уже есть в документе/);
    await s.act({ do: 'click', selector: '#dialog .primary' });
    assert.equal((await s.snapshot()).view.document.fields[0].count, 2, 'the second occurrence joined the first');

    // Renaming and taking the tag off.
    await s.act({ do: 'click', selector: '[data-action="rename"][data-tag="LBV_NUMBER"]' });
    await s.act({ do: 'set', selector: '#d-title', value: 'Номер договора (тест)' });
    await s.act({ do: 'click', selector: '#dialog .primary' });
    assert.equal((await s.snapshot()).view.document.fields[0].title, 'Номер договора (тест)');
    const whole = await s.evaluate('__mockWord.text()');
    await s.act({ do: 'click', selector: '[data-action="untag"][data-tag="LBV_LICENSEE_PHONE"]' });
    assert.match((await s.snapshot()).dialog.title, /Снять метку/);
    await s.act({ do: 'click', selector: '#dialog .primary' });
    assert.equal((await s.snapshot()).view.document.fields.length, 1);
    assert.equal(await s.evaluate('__mockWord.text()'), whole, 'the text stays where it was');

    // The place of article 3: the paragraphs of the article, selected whole.
    await s.select({ from: 'Лицензиат вправе использовать Шрифтовое ПО для встраивания', to: 'Лицензиат обязуется обеспечить должную защиту' });
    await s.act({ do: 'click', selector: '[data-action="zone"]' });
    state = await s.snapshot();
    assert.deepEqual([state.view.document.zone, state.view.document.zoneNote.paragraphs, state.view.document.zoneNote.numbered], [true, 13, true]);
    assert.match(state.notice.message, /Назначено: 13 абзацев, списком/);
    await s.act({ do: 'click', selector: '[data-action="refresh"]' });
    state = await s.snapshot();
    assert.deepEqual([state.view.document.zone, state.view.document.zoneNote.paragraphs, state.view.document.zoneNote.numbered], [true, 13, true], 'refresh recounts the saved zone');
    // What was found out about the place stays when the user leaves the view and comes back.
    await s.act({ do: 'tab', name: 'fields' });
    await s.act({ do: 'tab', name: 'template' });
    state = await s.snapshot();
    assert.deepEqual([state.view.document.zone, state.view.document.zoneNote && state.view.document.zoneNote.paragraphs], [true, 13], 'the note of the place survives leaving the view');
    assert.equal(await s.evaluate('__mockWord.text()'), whole, 'a zone changes no letter');

    // The document becomes the library's template.
    await s.act({ do: 'click', selector: '[data-action="save-template"]' });
    assert.match((await s.snapshot()).dialog.title, /Заменить шаблон договора/);
    await s.act({ do: 'click', selector: '#dialog .primary' });
    const saved = path.join(s.library, 'templates/contract.docx');
    const template = await describe(saved);
    assert.deepEqual(template.fields.map(entry => [entry.tag, entry.title, entry.count]), [['LBV_NUMBER', 'Номер договора (тест)', 2]]);
    assert.deepEqual([template.zone, LB.edit.zoneOf(await LB.docx.open(bytes(saved))).paragraphs], [true, 13]);
    assert.equal((await LB.docx.metadata(await LB.docx.open(bytes(saved)))).data.fields.LBV_NUMBER.key, 'NUMBER');
    assert.match((await s.snapshot()).notice.message, /Шаблон договора сохранён в библиотеке: полей — 1/);
  });

  await t.test('a second occurrence of a field is linked to the first', async () => {
    await s.open(await unmarked('invoice'), 'file:///Users/test/Счет.docx');
    await s.act({ do: 'tab', name: 'template' });
    assert.equal((await s.snapshot()).view.document.role, 'invoice', 'the name of the file says what kind of template it is');
    await s.select({ in: 'к Лицензионному договору', find: '___' });
    await s.act({ do: 'click', selector: '[data-action="make-field"]' });
    await s.act({ do: 'set', selector: '#d-title', value: 'Номер договора' });
    await s.act({ do: 'click', selector: '#dialog .primary' });
    assert.equal((await s.snapshot()).view.document.fields[0]?.count, 1, JSON.stringify([(await s.snapshot()).notice, (await s.snapshot()).dialog]));
    await s.select({ in: 'Индивидуальный предприниматель', after: 'Лицензионному договору №', find: '___' });
    await s.act({ do: 'click', selector: '[data-action="link"]' });
    const dialog = (await s.snapshot()).dialog;
    assert.deepEqual(dialog.choices.map(choice => [choice.value, choice.checked]), [['LBV_NUMBER', true]]);
    await s.act({ do: 'click', selector: '#dialog .primary' });
    assert.equal((await s.snapshot()).view.document.fields[0].count, 2, 'both occurrences carry the same field');
    await s.act({ do: 'click', selector: '[data-action="save-template"]' });
    await s.act({ do: 'click', selector: '#dialog .primary' });
    assert.equal((await describe(path.join(s.library, 'templates/invoice.docx'))).fields.find(entry => entry.key === 'NUMBER').count, 2);
  });

  await t.test('the catalogue of fields shows what the templates hold and changes it in the library', async () => {
    await s.act({ do: 'tab', name: 'fields' });
    let state = await s.snapshot();
    const number = state.view.fields.find(entry => entry.tag === 'LBV_NUMBER');
    assert.deepEqual(number.where.slice().sort(), ['Акт ×2', 'Договор ×2', 'Счёт ×2'].sort(), 'twice in every template: the act as it came, the contract and the invoice as marked in the steps before');
    // Every field of every template is listed once, and nothing else is.
    const held = new Set();
    for (const role of ['contract', 'invoice', 'act']) for (const field of (await describe(path.join(s.library, 'templates/' + role + '.docx'))).fields) held.add(field.tag);
    assert.deepEqual(new Set(state.view.fields.map(entry => entry.tag)), held);
    // Only what is looked for is listed.
    await s.run({ do: 'set', selector: '#find', value: 'договор' });
    // The name the field was given while marking is the name it goes by in the catalogue.
    assert.deepEqual((await s.snapshot()).view.fields.map(entry => entry.title), ['Дата договора', 'Номер договора (тест)']);
    await s.run({ do: 'set', selector: '#find', value: '' });
    assert.equal(await s.evaluate('document.getElementById("find").value'), '');
    // What has to be filled is said here and kept in every template that has the field.
    await s.act({ do: 'check', selector: 'input[data-flag="required"][data-tag="LBV_NUMBER"]', value: false });
    assert.equal((await s.snapshot()).view.fields.find(entry => entry.tag === 'LBV_NUMBER').required, false);
    for (const role of ['contract', 'invoice', 'act']) assert.equal((await describe(path.join(s.library, 'templates/' + role + '.docx'))).fields.find(entry => entry.tag === 'LBV_NUMBER').required, false, role);
    await s.act({ do: 'check', selector: 'input[data-flag="required"][data-tag="LBV_NUMBER"]', value: true });
    // A tag comes off every template; the text stays.
    const before = await textOf(path.join(s.library, 'templates/act.docx'));
    await s.act({ do: 'click', selector: '[data-action="drop"][data-tag="LBV_ACT_DATE"]' });
    await s.act({ do: 'click', selector: '#dialog .primary' });
    state = await s.snapshot();
    assert.equal(state.view.fields.some(entry => entry.tag === 'LBV_ACT_DATE'), false);
    const pkg = await LB.docx.open(bytes(path.join(s.library, 'templates/act.docx')));
    assert.equal(LB.docx.controls(pkg.doc).some(control => control.tag === 'LBV_ACT_DATE'), false);
    assert.equal(X.textOf(pkg.doc, true), before);
  });

  await t.test('the rights base is reordered, archived, restored and extended from a selection', async () => {
    await s.act({ do: 'tab', name: 'rights' });
    let state = await s.snapshot();
    assert.deepEqual([state.view.active.length, state.view.archived.length], [16, 0]);
    assert.equal(state.view.active[0], 'Базовая (offline)');
    await s.act({ do: 'click', selector: '[data-action="down"][data-id="bazovaya-offline"]' });
    state = await s.snapshot();
    assert.deepEqual(state.view.active.slice(0, 2), ['Базовая (online)', 'Базовая (offline)']);
    await s.act({ do: 'click', selector: '[data-action="up"][data-id="bazovaya-offline"]' });
    assert.equal((await s.snapshot()).view.active[0], 'Базовая (offline)');
    await s.act({ do: 'click', selector: '[data-action="archive"][data-id="testovaya-online"]' });
    await s.act({ do: 'click', selector: '#dialog .primary' });
    state = await s.snapshot();
    assert.deepEqual([state.view.active.length, state.view.archived], [15, ['Тестовая (online)']]);
    await s.act({ do: 'click', selector: '[data-action="restore"][data-id="testovaya-online"]' });
    assert.equal((await s.snapshot()).view.archived.length, 0);
    await s.act({ do: 'click', selector: '[data-action="edit"][data-id="veb-offline"]' });
    await s.act({ do: 'set', selector: '#d-description', value: 'Сайты, баннеры, электронные письма' });
    await s.act({ do: 'click', selector: '#dialog .primary' });
    assert.equal(json(path.join(s.library, 'rights/catalogue.json')).types.find(item => item.id === 'veb-offline').description, 'Сайты, баннеры, электронные письма');

    // A block is cut out of what is selected in the open document.
    const source = read('rights/bazovaya-offline.docx');
    const paragraphs = LB.docx.paragraphsText((await LB.docx.open(source)).doc);
    await s.open(source, 'file:///Users/test/Источник.docx');
    await s.act({ do: 'tab', name: 'rights' });
    await s.select({ from: 'Лицензиат вправе использовать Шрифт в оформлении', to: 'Лицензиат вправе использовать Шрифт для подготовки' });
    await s.act({ do: 'click', selector: '[data-action="cut"]' });
    await s.act({ do: 'set', selector: '#d-title', value: 'Веб-фрагмент' });
    await s.act({ do: 'click', selector: '#dialog .primary' });
    state = await s.snapshot();
    assert.ok(state.view.active.includes('Веб-фрагмент'), JSON.stringify([state.notice, state.dialog]));
    const made = json(path.join(s.library, 'rights/catalogue.json')).types.find(item => item.title === 'Веб-фрагмент');
    const block = await LB.docx.open(bytes(path.join(s.library, 'rights', made.file)));
    assert.deepEqual([LB.docx.describeBlock(block).paragraphs, LB.docx.describeBlock(block).text], [2, paragraphs[1] + '\n' + paragraphs[2]]);
    assert.equal(made.source.file, 'Источник.docx');
    assert.deepEqual(await s.evaluate('__mockWord.controls().map(control => control.tag)'), [], 'the marker is gone from the document');
    assert.equal(await s.evaluate('__mockWord.text()'), X.textOf((await LB.docx.open(source)).doc, true), 'the document lost no letter');
  });

  await t.test('the library goes to GitHub only when asked, and a conflict waits for a choice', { skip: !s.stand && 'no certificate this user trusts for localhost: the helper refuses any GitHub but the real one' }, async () => {
    await s.act({ do: 'tab', name: 'sync' });
    let state = await s.snapshot();
    assert.equal(state.view.status, 'setup');
    // The token goes into the real keychain under the name of the repository: this run has a repository of its own there.
    const REPO = 'example/panel-' + Date.now().toString(36);
    await s.act({ do: 'set', selector: '#sync-repo', value: 'https://github.com/' + REPO });
    await s.act({ do: 'set', selector: '#sync-branch', value: 'main' });
    assert.match(await s.evaluate('document.getElementById("sync-problems").textContent'), /Основная ветка запрещена/);
    assert.equal(await s.evaluate('document.querySelector("[data-action=\\"token-save\\"]").disabled'), true);
    await s.act({ do: 'set', selector: '#sync-branch', value: 'codex/word-library' });
    assert.deepEqual(json(path.join(s.library, 'state/settings.json')).sync, { repo: REPO, branch: 'codex/word-library', auto: false });
    await s.act({ do: 'set', selector: '#sync-token', value: TOKEN });
    await s.act({ do: 'click', selector: '[data-action="token-save"]' });
    state = await s.snapshot();
    assert.deepEqual([state.view.token, await s.evaluate('document.getElementById("sync-token").value')], [true, ''], 'the token is kept by the helper and leaves the page: ' + JSON.stringify(state.notice));
    assert.equal(JSON.stringify(json(path.join(s.library, 'state/settings.json'))).includes(TOKEN), false, 'the token is in no file of the library');

    // Everything goes up once; nothing leaves before that.
    assert.deepEqual(s.stand.log.filter(entry => entry.method === 'PUT'), []);
    await s.act({ do: 'click', selector: '[data-action="plan"]' });
    state = await s.snapshot();
    const inScope = (await s.evaluate('LBPanel.state.syncPlan.local && Object.keys(LBPanel.state.syncPlan.local)')).length;
    assert.equal(state.view.plan.status, 'local');
    assert.deepEqual(state.view.plan.changes.map(change => change.split(' ')[0]), Array(inScope).fill('upload'));
    assert.equal(await s.evaluate('document.querySelector("[data-action=\\"sync\\"]").disabled'), false);
    await s.act({ do: 'click', selector: '[data-action="sync"]' });
    assert.equal(s.stand.files.size, inScope);
    assert.equal(s.stand.files.has('state/form.json'), false, 'the form stays on this computer');
    assert.ok(fs.readdirSync(path.join(s.library, 'backups')).some(name => name.endsWith('.zip')), 'a ZIP copy is made before anything is sent');
    assert.equal((await s.snapshot()).view.status, 'synced');
    assert.equal(await s.evaluate('document.getElementById("foot-sync").textContent'), 'Синхронизировано');
    const base = json(path.join(s.library, 'state/sync.json')).base;
    assert.equal(Object.keys(base).length, inScope);

    // A change made here goes up; a change made there comes down.
    await s.act({ do: 'tab', name: 'rights' });
    await s.act({ do: 'click', selector: '[data-action="edit"][data-id="veb-offline"]' });
    await s.act({ do: 'set', selector: '#d-title', value: 'Веб-сайты (offline)' });
    await s.act({ do: 'click', selector: '#dialog .primary' });
    assert.equal(await s.evaluate('document.getElementById("foot-sync").textContent'), 'Есть изменения');
    await s.act({ do: 'tab', name: 'sync' });
    await s.act({ do: 'click', selector: '[data-action="plan"]' });
    assert.deepEqual((await s.snapshot()).view.plan.changes, ['upload rights/catalogue.json']);
    await s.act({ do: 'click', selector: '[data-action="sync"]' });
    const local = fs.readFileSync(path.join(s.library, 'rights/catalogue.json'));
    assert.deepEqual(s.stand.files.get('rights/catalogue.json').body, local);
    const remote = Buffer.from(JSON.stringify({ ...JSON.parse(local.toString()), updatedAt: '2027-01-01T00:00:00.000Z' }, null, 1) + '\n');
    s.stand.files.set('rights/catalogue.json', { sha: sha(remote), body: remote });
    await s.act({ do: 'click', selector: '[data-action="plan"]' });
    assert.deepEqual((await s.snapshot()).view.plan.changes, ['download rights/catalogue.json']);
    await s.act({ do: 'click', selector: '[data-action="sync"]' });
    assert.deepEqual(fs.readFileSync(path.join(s.library, 'rights/catalogue.json')), remote);

    // Changed on both sides: nothing moves until the user chooses.
    await s.act({ do: 'tab', name: 'rights' });
    await s.act({ do: 'click', selector: '[data-action="edit"][data-id="veb-offline"]' });
    await s.act({ do: 'set', selector: '#d-description', value: 'Изменено здесь' });
    await s.act({ do: 'click', selector: '#dialog .primary' });
    const here = fs.readFileSync(path.join(s.library, 'rights/catalogue.json'));
    const there = Buffer.from(JSON.stringify({ ...JSON.parse(remote.toString()), updatedAt: '2027-02-02T00:00:00.000Z' }, null, 1) + '\n');
    s.stand.files.set('rights/catalogue.json', { sha: sha(there), body: there });
    await s.act({ do: 'tab', name: 'sync' });
    await s.act({ do: 'click', selector: '[data-action="plan"]' });
    state = await s.snapshot();
    assert.deepEqual([state.view.status, state.view.plan.conflicts], ['conflict', ['rights/catalogue.json']]);
    assert.equal(await s.evaluate('document.querySelector("[data-action=\\"sync\\"]").disabled'), true, 'a conflict is not resolved by itself');
    assert.deepEqual(fs.readFileSync(path.join(s.library, 'rights/catalogue.json')), here, 'the local file is untouched while nothing is chosen');
    assert.equal(sha(s.stand.files.get('rights/catalogue.json').body), sha(there), 'GitHub is untouched while nothing is chosen');
    await s.act({ do: 'click', selector: '[data-action="compare"][data-path="rights/catalogue.json"]' });
    assert.ok(await s.evaluate('document.querySelectorAll(".diff .line.out").length') > 0, 'the difference is shown');
    await s.act({ do: 'pick', selector: 'select[data-choice="rights/catalogue.json"]', value: 'local' });
    assert.equal(await s.evaluate('document.querySelector("[data-action=\\"sync\\"]").disabled'), false);
    await s.act({ do: 'click', selector: '[data-action="sync"]' });
    assert.equal(sha(s.stand.files.get('rights/catalogue.json').body), sha(here), 'the version chosen went up');
    const kept = fs.readdirSync(path.join(s.library, 'state/conflicts')).flatMap(stamp => fs.readdirSync(path.join(s.library, 'state/conflicts', stamp, 'rights')).map(name => path.join(s.library, 'state/conflicts', stamp, 'rights', name)));
    assert.deepEqual(kept.map(file => fs.readFileSync(file)), [there], 'the version that gave way is kept beside the library');
    assert.equal((await s.snapshot()).view.status, 'synced');
    assert.equal(s.log.exceptions.length, 0);
    // The token leaves the keychain with the run that put it there.
    const target = '{ repo: LBPanel.state.settings.sync.repo, branch: "main" }';
    assert.deepEqual(await s.evaluate(`LBPanel.api("token/delete", ${target})`), { ok: true, stayed: false });
    assert.deepEqual(await s.evaluate(`LBPanel.api("token/has", ${target})`), { ok: true, present: false });
  });

  await t.test('every view fits a pane of 320 and of 480 points, light and dark', async () => {
    const overflow = [];
    async function checkStyles() {
      const styles = await s.evaluate(`(() => {
        const get = selector => getComputedStyle(document.querySelector(selector));
        const body = get('body');
        return [get('#view').paddingLeft, get('.brand').paddingLeft, get('.tabs').paddingLeft,
          get('#view h1').fontSize, get('.tabs button').fontSize, body.fontSize,
          [...document.querySelectorAll('#view button, #view input, #view select, #view textarea')].every(node =>
            getComputedStyle(node).fontFamily === body.fontFamily),
          [...document.querySelectorAll('#view input:not([type]), #view input[type=text], #view select')].every(node => getComputedStyle(node).minHeight === '32px')];
      })()`);
      assert.deepEqual(styles, ['12px', '12px', '12px', '16px', '13px', '13px', true, true]);
    }
    for (const [name, tab] of [['licence', 'licence'], ['fields', 'fields'], ['rights', 'rights'], ['template', 'template'], ['sync', 'sync']]) {
      await s.act({ do: 'tab', name: tab });
      for (const width of [320, 480]) {
        const metrics = await s.shoot(name, width);
        await checkStyles();
        if (metrics.scroll > metrics.inner || metrics.beyond.length) overflow.push({ tab, width, ...metrics });
      }
    }
    await s.evaluate('document.getElementById("language").value = "en"; document.getElementById("language").dispatchEvent(new Event("change"))');
    for (const tab of ['licence', 'fields', 'rights', 'template', 'sync']) {
      await s.act({ do: 'tab', name: tab });
      for (const width of [320, 480]) {
        const metrics = await s.shoot(tab + '-en', width, width === 320 ? 'light' : 'dark');
        await checkStyles();
        if (metrics.scroll > metrics.inner || metrics.beyond.length) overflow.push({ tab, width, ...metrics });
      }
    }
    await s.evaluate('document.getElementById("language").value = "auto"; document.getElementById("language").dispatchEvent(new Event("change"))');
    assert.deepEqual(overflow, [], 'nothing runs past the edge of the pane');
    await s.act({ do: 'tab', name: 'licence' });
    await s.shoot('licence', 320, 'dark');
    await s.act({ do: 'tab', name: 'template' });
    await s.shoot('template', 480, 'dark');
    assert.ok(fs.existsSync(path.join(SHOTS, 'licence-320-light.png')));
  });

  await t.test('the page loads the pinned Office library for Word on a Mac and on Windows from this computer only', async () => {
    for (const [platform, version] of [['Mac', '16.00'], ['Win32', '16.01']]) {
      const before = s.log.requests.length;
      await s.page({ word: false, query: '?_host_Info=Word$' + platform + '$' + version + '$ru-ru' });
      const asked = s.log.requests.slice(before);
      assert.ok(asked.includes(s.origin + '/vendor/office.js'), platform);
      assert.ok(asked.some(url => url.includes('/vendor/word-' + platform.toLowerCase() + '-' + version + '.js')), platform + ': ' + asked.join(' '));
      assert.ok(asked.every(url => url.startsWith(s.origin)), platform + ': nothing is loaded from the internet: ' + asked.filter(url => !url.startsWith(s.origin)).join(' '));
      await s.until('LBPanel.state.inWord === false', 'the pane to see there is no Word');
      assert.equal(await s.evaluate('document.getElementById("connection").textContent'), 'Без Word');
      await s.act({ do: 'tab', name: 'template' });
      assert.match(await s.evaluate('document.querySelector("#view").innerText'), /Поля размечаются в документе, открытом в Word/);
      await s.act({ do: 'tab', name: 'licence' });
      assert.equal(await s.evaluate('document.querySelector("#view h1").textContent'), 'Лицензия', 'everything but marking works in a browser');
    }
    // Outside Word the Office library itself fails to reach a host; that is its own doing.
    assert.deepEqual(s.log.exceptions.filter(text => !text.includes('/vendor/')), []);
    assert.deepEqual(s.log.console.filter(entry => !entry.where.includes('/vendor/')), []);
  });
});
