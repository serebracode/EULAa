// License Builder — checks and assembly: what must be true before a licence is built, and the
// documents that come out. «Проверить» and «Собрать» run the very same assembly; the second
// only stores what the first has already proved.
(function (root) {
  'use strict';
  const LB = root.LB, X = LB.xml;
  const ROLES = [['contract', 'Договор'], ['invoice', 'Счёт'], ['act', 'Акт']];
  const CURRENCY_WORDS = { BYN: /BYN|белорусск\w*[\s\u00a0]+рубл/i, RUB: /RUB|российск\w*[\s\u00a0]+рубл/i };
  const clean = value => String(value == null ? '' : value).trim();

  // The text a template keeps outside its fields. Nothing in it is ever rewritten by a build,
  // so a currency named there has to be the currency the licence is made in.
  function fixedText(pkg) {
    const inside = node => { for (let at = node.parent; at; at = at.parent) if (at.name === 'w:sdt') return true; return false; };
    return X.findAll(pkg.doc, node => node.type === 'element' && node.name === 'w:t').filter(node => !inside(node)).map(node => X.allText(node)).join('');
  }

  const has = (template, key) => !!template && template.fields.some(field => field.key === key);
  const titles = items => items.map(item => `«${item.title}»`).join(', ');

  // What has to be true before a build, asked of the templates and the form alone.
  function check(input) {
    const errors = [], warnings = [];
    const contract = input.templates.contract;
    if (!contract) errors.push({ code: 'template', message: 'В библиотеке нет шаблона договора. Откройте размеченный договор и сохраните его как шаблон во вкладке «Настроить шаблон».' });
    else if (!contract.zone) errors.push({ code: 'zone', message: 'В шаблоне договора нет места статьи 3. Откройте шаблон, выделите пункты статьи и нажмите «Место статьи 3».' });
    if (!input.blocks.length) errors.push({ code: 'rights', message: 'Не выбран ни один блок прав. Отметьте права в разделе «Права».' });
    for (const block of input.blocks) if (block.described.empty) errors.push({ code: 'empty-block', message: `Блок прав «${block.item.title}» пуст.` });
    for (const block of input.archived) errors.push({ code: 'archived', message: `Выбран архивированный тип «${block.title}». Верните его из архива или снимите отметку.` });
    if (input.duplicates.length) errors.push({ code: 'duplicate', message: `Один и тот же блок прав отмечен дважды: ${titles(input.duplicates)}.` });
    if (!LB.CURRENCIES[input.form.currency]) errors.push({ code: 'currency', message: 'Выберите валюту: BYN или RUB.' });
    for (const problem of input.resolved.problems) errors.push({ code: 'field', key: problem.key, message: problem.message });
    warnings.push(...input.resolved.notes);
    // A wrong sum is already reported through its field; a zero one is only worth a second look.
    try { if (LB.parseMoney(input.resolved.amount).whole === '0') warnings.push({ code: 'zero', message: 'Сумма равна нулю.' }); }
    catch (error) { /* reported as a field problem above */ }
    for (const [role, title] of ROLES) {
      const template = input.templates[role];
      if (!template) { if (role !== 'contract') warnings.push({ code: 'no-template', message: `Шаблон ${title.toLowerCase()}а не подключён: ${title.toLowerCase()} не будет собран.` }); continue; }
      const text = fixedText(input.packages[role]);
      for (const [code, pattern] of Object.entries(CURRENCY_WORDS)) {
        if (code !== input.form.currency && pattern.test(text)) warnings.push({ code: 'currency-mention', message: `${title}: в неизменяемом тексте шаблона названа валюта ${code}, выбрана ${input.form.currency || 'не выбранная валюта'}. Проверьте шаблон.` });
      }
    }
    // Requisites naming the other currency are a value, not the template: they are only pointed out.
    for (const field of input.fields || []) {
      if (!field.used || !/REQUISITES$/.test(field.key)) continue;
      for (const [code, pattern] of Object.entries(CURRENCY_WORDS)) {
        if (code !== input.form.currency && pattern.test(field.value || '')) warnings.push({ code: 'currency-mention', message: `${field.label}: в значении названа валюта ${code}, выбрана ${input.form.currency}. Проверьте реквизиты.` });
      }
    }
    return { errors, warnings };
  }

  // What the review shows: the rights, the fields as they will be written, the sum, the documents.
  function reviewOf(blocks, resolved, fields, documents) {
    const amount = fields.find(field => field.key === 'AMOUNT');
    return {
      rights: blocks.map(block => block.item.title),
      scope: resolved.scope,
      fields: fields.filter(field => field.used && field.kind !== 'computed').map(field => ({ label: field.label, value: field.value, where: field.where })),
      total: { amount: amount ? amount.value : '', currency: resolved.currency, words: resolved.words },
      documents: documents.map(document => ({ role: document.role, title: document.title, paragraphs: document.report.paragraphs, blocks: document.report.zone ? document.report.zone.blocks : null })),
    };
  }

  // The folder a build goes to: the day and the contract number, or the time when there is none.
  function folderName(form, now) {
    const day = now || new Date();
    const pad = value => String(value).padStart(2, '0');
    const number = clean(form.values.NUMBER);
    return `${day.getFullYear()}-${pad(day.getMonth() + 1)}-${pad(day.getDate())} ${number ? LB.slug(number) : 'без номера-' + pad(day.getHours()) + pad(day.getMinutes())}`;
  }

  // Build every document of the licence in memory. The blocks are the chosen rights in their
  // chosen order, each with the bytes of its file. With "check" for the last argument the
  // verdict and the review come back and nothing is built: the pane does so while the form changes.
  async function run(input, only) {
    const packages = {}, templates = {};
    for (const [role] of ROLES) {
      if (!input.templates[role] || !input.templates[role].length) continue;
      packages[role] = await LB.docx.open(input.templates[role]);
      templates[role] = LB.docx.describeTemplate(packages[role]);
    }
    const blocks = [];
    for (const block of input.blocks || []) {
      const pkg = await LB.docx.open(block.bytes);
      blocks.push({ item: block.item, bytes: block.bytes, pkg, described: LB.docx.describeBlock(pkg), list: packages.contract ? LB.docx.listModeFor(packages.contract, pkg) : 'keep' });
    }
    const blockFields = blocks.map(block => ({ title: block.item.title, fields: block.described.fields }));
    const rights = blocks.map(block => block.item);
    const model = LB.fields.model(templates, blockFields);
    const resolved = LB.fields.resolve(model.fields, input.form, rights);
    // The list of blocks is what gets built, so it is what the checks look at.
    const times = new Map();
    for (const block of blocks) times.set(block.item.id, (times.get(block.item.id) || 0) + 1);
    const once = blocks.filter((block, index) => blocks.findIndex(other => other.item.id === block.item.id) === index);
    const verdict = check({ templates, packages, blocks, resolved, fields: model.fields, form: input.form,
      archived: once.filter(block => block.item.archived).map(block => block.item), duplicates: once.filter(block => times.get(block.item.id) > 1).map(block => block.item) });
    // Before anything is built the review names the documents that will be.
    const planned = ROLES.filter(([role]) => packages[role]).map(([role, title]) => ({ role, title, report: {} }));
    const result = { ok: verdict.errors.length === 0, errors: verdict.errors, warnings: verdict.warnings, documents: [], review: reviewOf(blocks, resolved, model.fields, planned), folder: folderName(input.form), model };
    if (!result.ok || only === 'check') return result;
    const sources = blocks.map(block => ({ bytes: block.bytes, list: block.list }));
    for (const [role, title] of ROLES) {
      if (!packages[role]) continue;
      // A value takes the shape of the blank it fills: each document resolves the form by its own template.
      const own = Object.keys(templates).length > 1 ? LB.fields.resolve(LB.fields.model({ [role]: templates[role] }, blockFields).fields, input.form, rights) : resolved;
      result.errors.push(...own.problems.filter(problem => !result.errors.some(error => error.key === problem.key && error.message === problem.message)).map(problem => ({ code: 'field', key: problem.key, message: problem.message })));
      if (!result.ok) continue;
      let built;
      try {
        built = await LB.docx.build({ template: input.templates[role], blocks: sources, values: own.values, options: { bodyFontSize: input.settings.bodyFontSize } });
      } catch (error) {
        if (!error.code) throw error;
        result.errors.push({ code: error.code, message: `${title}: ${error.message}` });
        continue;
      }
      const scan = built.report.scan;
      // What a finished document must not show.
      if (scan.markers.length) result.errors.push({ code: 'markers', message: `${title}: остался технический текст — «${scan.markers[0].text}».` });
      if (scan.blanks.length) result.errors.push({ code: 'blanks', message: `${title}: остались незаполненные прочерки — «${scan.blanks[0].text}».` });
      if (scan.emptyFields.length) result.errors.push({ code: 'empty', message: `${title}: остались пустые поля — ${scan.emptyFields.join(', ')}.` });
      if (built.report.zone && !built.report.zone.onlySelectedBlocks) result.errors.push({ code: 'zone', message: 'Статья 3 содержит не только выбранные блоки.' });
      if (built.report.zone && !built.report.zone.list) result.warnings.push({ code: 'zone-list', message: 'Статья 3 в шаблоне не является списком: пункты блоков не перенумерованы.' });
      const renumbered = blocks.filter((block, index) => sources[index].list === 'article');
      if (built.report.renumbered && renumbered.length) result.warnings.push({ code: 'renumbered', message: `Пронумерованы как пункты статьи 3: ${titles(renumbered.map(block => block.item))}.` });
      result.documents.push({ role, title, file: `${role}.docx`, bytes: built.bytes, text: built.text, report: built.report });
    }
    // The same number and the same sum in every document.
    const number = clean(input.form.values.NUMBER);
    for (const document of result.documents) {
      if (has(templates[document.role], 'NUMBER') && number && !document.text.includes(number)) result.errors.push({ code: 'number', message: `${document.title}: номер договора «${number}» не совпадает с указанным в форме.` });
      if (has(templates[document.role], 'INVOICE_NUMBER') && clean(input.form.values.INVOICE_NUMBER) && !document.text.includes(clean(input.form.values.INVOICE_NUMBER))) result.errors.push({ code: 'number', message: `${document.title}: номер счёта не совпадает с указанным в форме.` });
    }
    if (has(templates.invoice, 'NUMBER') && !has(templates.contract, 'NUMBER') && number) result.warnings.push({ code: 'number', message: 'Номер договора есть в счёте, но шаблон договора его не содержит.' });
    result.ok = result.errors.length === 0;
    result.review = reviewOf(blocks, resolved, model.fields, result.documents);
    return result;
  }

  Object.assign(LB, { assemble: { ROLES, fixedText, check, folderName, run } });
})(typeof globalThis !== 'undefined' ? globalThis : this);
