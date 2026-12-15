// License Builder — the licence form: which fields a licence has, where each one goes and
// what it becomes in the documents. The form is built from the marked templates, so nobody
// has to assign technical names by hand.
(function (root) {
  'use strict';
  const LB = root.LB;

  const SECTIONS = [
    { id: 'license', title: 'Лицензия' },
    { id: 'document', title: 'Данные документа' },
    { id: 'licensee', title: 'Лицензиат' },
    { id: 'licensor', title: 'Лицензиар' },
    { id: 'sum', title: 'Сумма' },
  ];
  const ROLE_TITLES = { contract: 'Договор', invoice: 'Счёт', act: 'Акт' };
  // The fields every licence has. One that no template knows is still asked for, and reported as unused.
  const KEYS = {
    NUMBER: { label: 'Номер договора', section: 'document', kind: 'text', always: true },
    DATE: { label: 'Дата договора', section: 'document', kind: 'date', always: true, hint: 'Например: 2 декабря 2026 года или 02.12.2026' },
    CITY: { label: 'Город', section: 'document', kind: 'text', always: true },
    LICENSE_SCOPE: { label: 'Название лицензии', section: 'license', kind: 'text', hint: 'Пустое поле заполняется названиями выбранных прав' },
    INVOICE_NUMBER: { label: 'Номер счёта', section: 'document', kind: 'text' },
    INVOICE_DATE: { label: 'Дата счёта', section: 'document', kind: 'date' },
    ACT_DATE: { label: 'Дата акта', section: 'document', kind: 'date' },
    FONT_NAME: { label: 'Шрифтовой комплекс', section: 'license', kind: 'text' },
    FONT_FEATURES: { label: 'Дополнительные характеристики', section: 'license', kind: 'multiline', hint: 'Пустое поле заполняется объёмом прав' },
    LICENSEE: { label: 'Лицензиат', section: 'licensee', kind: 'text', always: true, hint: 'Название без склонения — в реквизитах и под подписью' },
    LICENSEE_PREAMBLE: { label: 'Лицензиат в преамбуле', section: 'licensee', kind: 'text', hint: 'Отдельно, если нужно; пустое поле берёт название лицензиата' },
    LICENSEE_REPRESENTATIVE: { label: 'В лице', section: 'licensee', kind: 'text', hint: 'Например: директора Иванова Ивана Ивановича' },
    LICENSEE_AUTHORITY: { label: 'Основание полномочий', section: 'licensee', kind: 'text', hint: 'Например: Устава или доверенности № 12 от 3 февраля 2026 года' },
    LICENSEE_PHONE: { label: 'Телефон лицензиата', section: 'licensee', kind: 'text' },
    LICENSEE_EMAIL: { label: 'E-mail лицензиата', section: 'licensee', kind: 'text' },
    LICENSEE_REQUISITES: { label: 'Реквизиты лицензиата', section: 'licensee', kind: 'multiline' },
    LICENSEE_SIGNATORY: { label: 'ФИО под подписью', section: 'licensee', kind: 'text', hint: 'Без склонения' },
    LICENSOR: { label: 'Лицензиар', section: 'licensor', kind: 'text', always: true },
    LICENSOR_REQUISITES: { label: 'Реквизиты лицензиара', section: 'licensor', kind: 'multiline', always: true },
    AMOUNT: { label: 'Сумма', section: 'sum', kind: 'money', always: true, hint: 'Цифрами без пробелов: 1200 или 1200,00' },
    AMOUNT_WORDS: { label: 'Сумма прописью', section: 'sum', kind: 'computed', always: true },
  };
  // The amount in words is written by the program; everything else is what the user typed.
  const COMPUTED = /^AMOUNT_WORDS$/;
  // Fields the program fills from what was chosen: never asked of the user.
  const WRITTEN = /^(LICENSE_SCOPE|FONT_FEATURES|AMOUNT_WORDS)$/;
  // A blank shaped like a date marks a date, whatever the field is called.
  const DATE_LIKE = /^(«_+»\s+)?_+(\._+){0,2}(\.\d{4})?(\s+20__\s+года)?$/;
  // The phrase in front of the authority blank, in any of its grammatical forms.
  const AUTHORITY_LEAD = /^действующ[а-яё]*\s+на\s+основании[\s:—–-]+/i;

  const clean = value => LB.cleanText(String(value == null ? '' : value)).replace(/\r\n?/g, '\n').trim();

  function kindOf(entry) {
    const known = KEYS[entry.key];
    if (known) return known.kind;
    return DATE_LIKE.test(entry.example.trim()) ? 'date' : entry.multiline ? 'multiline' : 'text';
  }

  function blank(key, known) {
    return { key, label: known.label, tags: [], example: '', multiline: false, required: false, phrase: '', wrap: null, count: 0, where: [] };
  }

  // One entry per field of the chosen templates and blocks, and one for every field a licence
  // has. A field no template knows is shown only when every licence has it; the others are kept
  // to report a value that would go nowhere.
  function model(templates, blocks) {
    const entries = new Map();
    const add = (field, where) => {
      const key = field.key || String(field.tag || '').slice(4);
      const entry = entries.get(key) || blank(key, {});
      if (field.tag && !entry.tags.includes(field.tag)) entry.tags.push(field.tag);
      entry.count += field.count || 0;
      if (where && !entry.where.includes(where)) entry.where.push(where);
      if (!entry.label || entry.label === entry.key) entry.label = field.title || entry.label;
      if (field.multiline) entry.multiline = true;
      if (field.phrase && !entry.phrase) entry.phrase = field.phrase;
      if (field.wrap && !entry.wrap) entry.wrap = field.wrap;
      if (!entry.example.trim() && field.example) entry.example = field.example;
      // A field is required where any of its controls is, unless that one is marked optional.
      if (field.tag) entry.required = entry.required || field.required !== false;
      if (WRITTEN.test(key)) entry.required = false;
      entries.set(key, entry);
    };
    for (const [role, template] of Object.entries(templates || {})) if (template) for (const field of template.fields) add(field, ROLE_TITLES[role] || role);
    for (const block of blocks || []) for (const field of block.fields || []) add({ ...field, count: 1 }, block.title);
    for (const [key, known] of Object.entries(KEYS)) if (!entries.has(key)) entries.set(key, blank(key, known));
    for (const entry of entries.values()) {
      const known = KEYS[entry.key] || {};
      entry.label = known.label || entry.label;
      entry.hint = known.hint || '';
      entry.kind = kindOf(entry);
      entry.section = known.section || 'extra';
      entry.used = entry.tags.length > 0;
    }
    const order = Object.keys(KEYS);
    const inOrder = (a, b) => {
      const rank = key => order.includes(key) ? order.indexOf(key) : order.length;
      return rank(a.key) - rank(b.key) || a.label.localeCompare(b.label, 'ru');
    };
    const shown = entry => entry.used || !KEYS[entry.key] || KEYS[entry.key].always;
    const sections = SECTIONS.concat([{ id: 'extra', title: 'Дополнительные поля' }])
      .map(section => ({ id: section.id, title: section.title, fields: [...entries.values()].filter(entry => entry.section === section.id && shown(entry)).sort(inOrder) }))
      .filter(section => section.fields.length);
    return { sections, fields: [...entries.values()] };
  }

  // The licence takes its name from the chosen rights, as the retained VBA editor does.
  function scopeOf(rights) { return (rights || []).map(right => right.title).join(' + '); }

  // A licence form with what the library settings already know.
  function blankForm(settings) {
    const source = settings || {};
    // The licensor is named by the templates themselves; only the requisites are filled in.
    const known = { CITY: source.city, LICENSOR_REQUISITES: source.licensor && source.licensor.requisites, LICENSEE_REQUISITES: source.licenseeRequisitesTemplate };
    const values = {};
    for (const [key, value] of Object.entries(known)) if (clean(value)) values[key] = clean(value);
    return { schema: 'licensebuilder/form/1', currency: LB.CURRENCIES[source.currency] ? source.currency : 'BYN', values, rights: [], updatedAt: null };
  }

  // A loaded form, brought to shape whatever it went through.
  function normalizeForm(form, settings) {
    const out = blankForm(settings);
    if (!form || typeof form !== 'object') return out;
    if (LB.CURRENCIES[form.currency]) out.currency = form.currency;
    if (form.values && typeof form.values === 'object') {
      for (const [key, value] of Object.entries(form.values)) {
        if (/^[A-Z0-9_-]{1,60}$/.test(key) && (typeof value === 'string' || typeof value === 'number') && clean(value)) out.values[key] = clean(value);
      }
    }
    if (Array.isArray(form.rights)) out.rights = [...new Set(form.rights.filter(id => typeof id === 'string' && id))];
    out.updatedAt = typeof form.updatedAt === 'string' ? form.updatedAt : null;
    return out;
  }

  // The authority as the document needs it: the rest of the sentence when the template already
  // writes the lead-in, the whole phrase when it does not.
  function authority(raw, phrase) {
    let value = clean(raw);
    if (phrase || AUTHORITY_LEAD.test(value)) value = value.replace(AUTHORITY_LEAD, '');
    if (!phrase && value && !/^действующ/i.test(value)) value = 'действующего на основании ' + value;
    return value;
  }

  // What goes into every field: a value per control tag.
  function resolve(fields, form, rights) {
    const typed = (form && form.values) || {};
    const currency = (form && form.currency) || '';
    const scope = scopeOf(rights);
    const values = {}, problems = [], notes = [];
    const words = (() => {
      try { return { text: LB.moneyWords(clean(typed.AMOUNT), currency) }; }
      catch (error) { return { error: error }; }
    })();
    for (const entry of fields) {
      let raw = clean(typed[entry.key]), text = raw;
      if (entry.key === 'LICENSEE_PREAMBLE' && !raw) { raw = clean(typed.LICENSEE); text = raw; }
      if (entry.key === 'LICENSEE_AUTHORITY') text = authority(raw, entry.phrase);
      if (entry.key === 'LICENSE_SCOPE' && !raw) text = scope;
      if (entry.key === 'FONT_FEATURES' && !raw) text = scope ? 'Объём прав: ' + scope : '';
      if (COMPUTED.test(entry.key)) {
        text = entry.key === 'AMOUNT_WORDS' && words.text ? (entry.wrap ? entry.wrap[0] + words.text + entry.wrap[1] : words.text) : '';
        // The sum in words cannot be wrong on its own: a sum that is there and cannot be said is
        // reported at the sum, and only if the sum has not been reported there already.
        if (words.error && clean(typed.AMOUNT) && !problems.some(problem => problem.key === 'AMOUNT')) problems.push({ key: 'AMOUNT', message: `Сумма: ${words.error.message}` });
      } else if (entry.kind === 'date' && raw) {
        try { text = LB.formatDate(LB.normalizeDate(raw, entry.label), entry.example); }
        catch (error) { text = ''; problems.push({ key: entry.key, message: error.message }); }
      } else if (entry.kind === 'money' && raw) {
        try { const money = LB.parseMoney(raw); text = `${money.whole},${money.cents}`; }
        catch (error) { text = ''; problems.push({ key: entry.key, message: error.message }); }
      }
      // A value that is there and cannot be written is said so above; only a missing one is asked for.
      if (!text && !raw && entry.used && entry.required && !WRITTEN.test(entry.key)) problems.push({ key: entry.key, message: `Заполните поле «${entry.label}»`, where: entry.where });
      for (const tag of entry.tags) values[tag] = text;
      entry.value = text;
      if (!entry.used && raw) notes.push({ code: 'unused', key: entry.key, message: `Значение «${entry.label}» не попадёт в документы: ни один шаблон не содержит такого поля.` });
    }
    return { values, problems, notes, scope, currency, words: words.text || '', amount: clean(typed.AMOUNT) };
  }

  // The tag of a field made in the panel: readable, unique, and never one of the zone's.
  function fieldTag(title, taken) {
    const base = 'LBV_' + LB.slug(title).toUpperCase().replace(/-/g, '_').slice(0, 56);
    let tag = base;
    for (let n = 2; taken.includes(tag) || tag === LB.docx.ZONE; n++) tag = `${base}_${n}`;
    return tag;
  }

  Object.assign(LB, { fields: { SECTIONS, KEYS, ROLE_TITLES, WRITTEN, model, scopeOf, blankForm, normalizeForm, resolve, authority, fieldTag } });
})(typeof globalThis !== 'undefined' ? globalThis : this);
