// License Builder — the «Настроить шаблон» view, where fields are marked in the open document,
// and the «Поля документа» view, the catalogue of what the library's templates hold.
(function (root) {
  'use strict';
  const LB = root.LB, Panel = root.LBPanel, state = Panel.state;
  const esc = Panel.esc, icon = Panel.icon;
  const FIELD = LB.docx.FIELD, ZONE = LB.docx.ZONE;
  const clip = text => { const line = text.replace(/\s+/g, ' ').trim(); return line.length > 90 ? line.slice(0, 90) + '…' : line; };
  const genitive = role => Panel.ROLES.find(item => item[0] === role)[2];

  // ---- the open document ------------------------------------------------------------------------------------
  Panel.refreshDocument = async () => {
    state.readError = null;
    if (!state.inWord) { state.document = null; return; }
    const [controls, metadata, selection] = await Promise.all([LB.word.controls(), LB.word.metadata(), LB.word.selection()]);
    const info = LB.word.info(), before = state.document;
    const zone = controls.find(control => control.tag === ZONE);
    // What was found out about the place of article 3 stays with it while the same control is there.
    const kept = before && before.zoneCheck && zone && before.controls.some(control => control.id === zone.id) ? before : null;
    state.document = { info, controls, metadata, selection, role: roleOf(info, metadata), zoneCheck: kept && kept.zoneCheck, zoneNote: kept && kept.zoneNote };
    // A pane that has just loaded says what the place holds; the file is read once for that.
    if (zone && !kept) await checkZone().catch(() => {});
  };

  // What kind of template the document is: what it says of itself, or what its name says.
  function roleOf(info, metadata) {
    if (metadata && ['contract', 'invoice', 'act'].includes(metadata.kind)) return metadata.kind;
    const name = info.name.toLowerCase();
    if (/сч[её]т|invoice|schet/.test(name)) return 'invoice';
    if (/акт|[^a-z]act[^a-z]|-act/.test(name)) return 'act';
    return 'contract';
  }

  // The fields of the open document: one entry per tag, with every place it is in.
  function fields() {
    const doc = state.document, map = new Map();
    const props = doc.metadata && doc.metadata.fields && typeof doc.metadata.fields === 'object' ? doc.metadata.fields : {};
    for (const control of doc.controls) {
      if (!control.tag.startsWith(FIELD)) continue;
      const entry = map.get(control.tag) || { tag: control.tag, key: control.tag.slice(4), title: '', count: 0, occurrences: [], required: true, multiline: false };
      entry.count++;
      entry.occurrences.push(control);
      entry.title = entry.title || control.title || control.tag.slice(4).toLowerCase().replace(/_/g, ' ');
      map.set(control.tag, entry);
    }
    for (const [tag, propsOfTag] of Object.entries(props)) {
      const entry = map.get(tag);
      if (!entry || !propsOfTag || typeof propsOfTag !== 'object') continue;
      if (propsOfTag.title) entry.title = propsOfTag.title;
      entry.required = propsOfTag.required !== false;
      // Several paragraphs in the document make several lines, whatever the metadata says: the
      // pane writes "one line" for every field it makes.
      entry.multiline = !!propsOfTag.multiline || entry.occurrences.some(control => /[\r\n]/.test(control.text));
      if (propsOfTag.key) entry.key = propsOfTag.key;
    }
    return [...map.values()];
  }

  // A field written into the metadata of the open document. A name that is already there is kept
  // unless the change is the name itself.
  async function mark(tag, title, props) {
    const data = await LB.word.metadata() || { schema: LB.edit.SCHEMA, kind: '', source: null, fields: {} };
    LB.edit.entry(data, tag, title, props);
    await LB.word.setMetadata(data);
  }
  async function unmark(tag) {
    const data = await LB.word.metadata();
    if (!data || !data.fields || !data.fields[tag]) return;
    delete data.fields[tag];
    await LB.word.setMetadata(data);
  }

  // Whether the place marked as article 3 holds whole paragraphs of a list.
  // The place of article 3 is judged on the file of the document, which Word hands out as it
  // was saved: until the document is saved the selection cannot be counted.
  async function checkZone() {
    const zone = await LB.edit.zoneOf(await LB.docx.open(await LB.word.bytes()));
    state.document.zoneCheck = zone;
    state.document.zoneNote = zone && zone.paragraphs ? `Назначено: ${zone.paragraphs} ${plural(zone.paragraphs)}${zone.numbered ? ', списком' : ''}.`
      : zone ? 'Назначено внутри одного абзаца. Для статьи 3 выделяйте пункты целиком, от первого до последнего.'
      : 'Назначено. Сохраните документ в Word, чтобы программа могла проверить выделение.';
    return state.document.zoneNote;
  }
  // What is selected is read at the moment of the action: the user may have selected after the
  // pane last looked.
  async function selection() {
    const live = await LB.word.selection();
    if (state.document) state.document.selection = live;
    return live.text;
  }

  const plural = count => count === 1 ? 'абзац' : count < 5 ? 'абзаца' : 'абзацев';
  const times = count => count === 1 ? 'вхождение' : count < 5 ? 'вхождения' : 'вхождений';

  function render() {
    if (!state.inWord) return `<div class="page-head"><h1>Настроить шаблон</h1></div>
      <div class="notice inline">${icon('info')}<span>Поля размечаются в документе, открытом в Word. Откройте документ и нажмите на ленте Word кнопку «License Builder».</span></div>
      <details class="more"><summary>Открыть шаблон из библиотеки</summary><div class="toolbar">${Panel.ROLES.map(([role, title]) => `<button type="button" class="btn" data-action="open-template" data-role="${role}"${state.templates[role] ? '' : ' disabled'}>${icon('folder')}${title}</button>`).join('')}</div></details>`;
    // Word has not let the open document be read: said so, and nothing here is drawn half-way.
    if (!state.document) return `<div class="page-head"><h1>Настроить шаблон</h1></div>
      <div class="notice inline error">${icon('error')}<span>Открытый документ не читается. Возможно, Word занят или документ открыт в защищённом режиме.${state.readError ? ' ' + esc(state.readError) : ''}</span></div>
      <div class="toolbar"><button type="button" class="btn" data-action="refresh">${icon('refresh')}Попробовать снова</button></div>`;
    const doc = state.document, list = fields(), zone = doc.controls.find(control => control.tag === ZONE);
    const selected = doc.selection.text.trim();
    return `<div class="page-head"><h1>Настроить шаблон</h1><p class="lead">Помечайте поля в открытом документе. Текст остаётся на месте, меток в документе не видно.</p></div>
      <div class="doc"><span class="doc-name">${icon('document')}${esc(doc.info.name)}</span>${doc.info.mode === 'ReadOnly' ? '<span class="chip bad">Только для чтения</span>' : ''}
        <span class="meta">полей: ${list.length} · место статьи 3: ${zone ? 'назначено' : 'не назначено'}</span></div>
      <section class="section" aria-labelledby="h-selection">
        <div class="section-head"><h2 id="h-selection">Выделение</h2><button type="button" class="btn subtle small" data-action="refresh">${icon('refresh')}Обновить</button></div>
        <p class="preview" id="selection" data-derived="selection">${selected ? `«${esc(clip(doc.selection.text))}»` : 'Ничего не выделено. Выделите текст в документе; панель увидит его, когда вернётся фокус.'}</p>
        <div class="toolbar">
          <button type="button" class="btn primary" data-action="make-field">Сделать полем</button>
          <button type="button" class="btn" data-action="link"${list.length ? '' : ' disabled'}>Связать с существующим</button>
          <button type="button" class="btn" data-action="zone"${zone ? ' title="Место статьи 3 уже назначено"' : ''}>${zone ? 'Переназначить статью 3' : 'Место статьи 3'}</button>
        </div>
      </section>
      <section class="section" aria-labelledby="h-fields">
        <div class="section-head"><h2 id="h-fields">Поля в документе</h2><span class="meta">${list.length}</span></div>
        ${list.length ? `<ul class="list">${list.map(entry => `<li class="row">
          <div class="row-main">
            <span class="title">${esc(entry.title)}</span>
            <span class="meta">${entry.count} ${times(entry.count)} · ${entry.required ? 'обязательное' : 'необязательное'}${entry.multiline ? ' · многострочное' : ''}</span>
            <ul class="occurrences">${entry.occurrences.map(control => `<li><span class="sample">${esc(clip(control.text)) || '<пусто>'}</span><button type="button" class="link" data-action="show" data-id="${esc(control.id)}">Показать</button></li>`).join('')}</ul>
          </div>
          <div class="row-tools"><button type="button" class="btn subtle small" data-action="rename" data-tag="${esc(entry.tag)}">Переименовать</button>
            <button type="button" class="btn subtle small" data-action="untag" data-tag="${esc(entry.tag)}">Удалить метку</button></div>
        </li>`).join('')}</ul>` : '<p class="help">В документе пока нет полей. Выделите текст и нажмите «Сделать полем».</p>'}
      </section>
      <section class="section" aria-labelledby="h-zone">
        <div class="section-head"><h2 id="h-zone">Статья 3</h2>${zone ? '<span class="chip ok">место назначено</span>' : ''}</div>
        ${zone ? `<p class="help" id="zone-info">${esc(state.document.zoneNote || '')}</p><div class="toolbar"><button type="button" class="btn" data-action="show" data-id="${esc(zone.id)}">Показать</button>
            <button type="button" class="btn" data-action="unzone">Снять метку</button></div>`
          : '<p class="help">Не назначено. Выделите в документе все пункты статьи 3 — от первого до последнего — и нажмите «Место статьи 3». При сборке на это место встают выбранные блоки прав.</p>'}
      </section>
      <section class="section" aria-labelledby="h-save">
        <div class="section-head"><h2 id="h-save">Сохранить как шаблон</h2></div>
        <div class="field"><label for="role">Шаблон в библиотеке</label><select id="role" data-role="1">${Panel.ROLES.map(([role, title]) => `<option value="${role}"${doc.role === role ? ' selected' : ''}>${title}</option>`).join('')}</select></div>
        <p class="help" id="save-summary">${saveSummary()}</p>
        <p class="help">В библиотеку попадает документ как он открыт сейчас, вместе с разметкой. Поля формы собираются из шаблонов библиотеки.</p>
        <div class="toolbar"><button type="button" class="btn primary" data-action="save-template">Сохранить в библиотеку</button>
          <button type="button" class="btn subtle" data-action="open-template" data-role="${esc(doc.role)}"${state.templates[doc.role] ? '' : ' disabled'}>Открыть сохранённый</button></div>
        <details class="more"><summary>Открыть другой шаблон из библиотеки</summary><div class="toolbar">${Panel.ROLES.map(([role, title]) => `<button type="button" class="btn" data-action="open-template" data-role="${role}"${state.templates[role] ? '' : ' disabled'}>${icon('folder')}${title}</button>`).join('')}</div></details>
      </section>`;
  }
  const saveSummary = () => {
    const doc = state.document;
    const zone = doc.controls.some(control => control.tag === ZONE);
    return `Полей: ${fields().length} · место статьи 3: ${zone ? 'есть' : 'нет'} · ${state.templates[doc.role] ? `шаблон ${genitive(doc.role)} в библиотеке будет заменён` : `шаблона ${genitive(doc.role)} в библиотеке ещё нет`}.`;
  };

  async function link(entry) {
    if (!(await selection()).trim()) throw new LB.LbError('selection', 'Ничего не выделено. Выделите текст в документе и повторите.');
    await LB.word.wrap(entry.tag, entry.title);
    Panel.notify(`Выделение связано с полем «${entry.title}».`, 'success');
    await Panel.refreshDocument();
  }

  const actions = {
    refresh: async () => {
      await Panel.refreshDocument();
      // Saved since it was assigned: the place of article 3 can be counted now.
      if (state.document && state.document.controls.some(control => control.tag === ZONE)) await checkZone().catch(() => {});
    },
    'make-field': async () => {
      const doc = state.document, list = fields(), selected = (await selection()).trim();
      if (!selected) throw new LB.LbError('selection', 'Ничего не выделено. Выделите текст в документе и повторите.');
      const named = new Set(list.map(entry => entry.title.toLowerCase()));
      const suggestions = Object.values(LB.fields.KEYS).map(known => known.label).filter(label => !named.has(label.toLowerCase()));
      const answers = await Panel.form({ title: 'Новое поле', text: `Выделено: «${clip(selected)}»`, ok: 'Сделать полем', list: `<datalist id="known-names">${suggestions.map(label => `<option value="${esc(label)}"></option>`).join('')}</datalist>`,
        fields: [{ name: 'title', label: 'Название поля', required: true, placeholder: 'Например: Срок поставки', hint: 'Тип поля определяется автоматически. Чтобы поле попало в форму лицензии, назовите его как в форме: Номер договора, Дата договора, Город, Сумма и так далее.' }] });
      if (!answers) return;
      const title = answers.title.trim(), same = list.find(entry => entry.title.toLowerCase() === title.toLowerCase());
      if (same) {
        if (!await Panel.confirm({ title: `Поле «${same.title}» уже есть в документе`, text: 'Связать выделение с ним? Второе вхождение получит то же значение.', ok: 'Связать' })) return;
        await link(same);
        return;
      }
      const known = LB.edit.knownField(title), taken = doc.controls.map(control => control.tag);
      const tag = known && !taken.includes(known.tag) ? known.tag : LB.fields.fieldTag(title, taken);
      await LB.word.wrap(tag, title);
      await mark(tag, title);
      Panel.notify(`Поле «${title}» создано.`, 'success');
      await Panel.refreshDocument();
    },
    link: async () => {
      const list = fields();
      if (!list.length) throw new LB.LbError('field', 'В документе пока нет полей. Сначала сделайте поле кнопкой «Сделать полем».');
      const answers = await Panel.form({ title: 'Связать с существующим полем', text: `Выделено: «${clip((await selection()).trim())}»`, ok: 'Связать',
        fields: [{ name: 'tag', type: 'radio', label: 'Поле', value: list[0].tag, options: list.map(entry => ({ value: entry.tag, label: entry.title, note: `${entry.count} вх.` })) }] });
      if (answers) await link(list.find(entry => entry.tag === answers.tag));
    },
    zone: async () => {
      const doc = state.document;
      if (!(await selection()).trim()) throw new LB.LbError('selection', 'Ничего не выделено. Выделите пункты статьи 3 в документе и повторите.');
      if (doc.controls.some(control => control.tag === ZONE)) {
        if (!await Panel.confirm({ title: 'Назначить место статьи 3 заново?', text: 'Прежняя метка снимется, текст останется. Новым местом станет текущее выделение.', ok: 'Назначить' })) return;
        await LB.word.remove(ZONE);
      }
      await LB.word.wrap(ZONE, 'Статья 3');
      await Panel.refreshDocument();
      Panel.notify('Место статьи 3 назначено. ' + await checkZone().catch(() => 'Сохраните документ в Word.'), 'success');
    },
    show: target => LB.word.select(target.dataset.id),
    rename: async target => {
      const tag = target.dataset.tag, entry = fields().find(item => item.tag === tag);
      const answers = await Panel.form({ title: 'Переименовать поле', fields: [{ name: 'title', label: 'Название поля', value: entry.title, required: true, hint: `Название меняется во всех ${entry.count} местах.` }] });
      if (!answers) return;
      const title = answers.title.trim();
      if (!title) throw new LB.LbError('field', 'Название поля не может быть пустым.');
      await LB.word.rename(tag, title);
      await mark(tag, title, { title });
      await Panel.refreshDocument();
    },
    untag: async target => {
      const tag = target.dataset.tag, entry = fields().find(item => item.tag === tag);
      if (!await Panel.confirm({ title: `Снять метку с поля «${entry.title}»?`, text: `Метка снимется с ${entry.count} мест, текст в документе останется.`, ok: 'Снять метку' })) return;
      await LB.word.remove(tag);
      await unmark(tag);
      Panel.notify(`Метка снята, текст остался на месте.`, 'success');
      await Panel.refreshDocument();
    },
    unzone: async () => {
      if (!await Panel.confirm({ title: 'Снять метку места статьи 3?', text: 'Текст статьи останется в документе как есть. При сборке это место не будет заполняться.', ok: 'Снять метку' })) return;
      await LB.word.remove(ZONE);
      await Panel.refreshDocument();
    },
    'save-template': async () => {
      const doc = state.document, role = state.document.role;
      const data = await LB.word.file();
      const count = LB.docx.controls((await LB.docx.open(data)).doc).filter(control => control.tag.startsWith(FIELD)).length;
      const replacing = !!state.templates[role];
      const question = !count ? { title: 'В документе нет полей', text: 'Сохранить его как шаблон без полей?', ok: 'Сохранить' }
        : replacing ? { title: `Заменить шаблон ${genitive(role)}?`, text: 'Шаблон в библиотеке будет заменён документом как он открыт сейчас. Договоры, собранные раньше, не меняются.', ok: 'Заменить' } : null;
      if (question && !await Panel.confirm(question)) return;
      if (role === 'contract') state.zoneOffered = false;
      const made = await LB.edit.template(data, { kind: role, source: { file: doc.info.name, importedAt: LB.nowISO() } });
      await Panel.write('templates/' + role + '.docx', made.bytes);
      await Panel.loadTemplate(role);
      state.built = null;
      Panel.libraryChanged();
      await Panel.recheck();
      Panel.notify(`Шаблон ${genitive(role)} сохранён в библиотеке: полей — ${made.fields.length}.`, 'success');
      // Asked once while the contract template has no place for article 3, and not again.
      if (role === 'contract' && !made.zone && !state.zoneOffered) {
        state.zoneOffered = true;
        if (await Panel.confirm({ title: 'В шаблоне нет места статьи 3', text: 'Выделите в документе все пункты статьи 3 и нажмите «Место статьи 3», затем сохраните шаблон ещё раз. Договор нельзя собрать без этого места.', ok: 'Понятно', cancel: 'Позже' })) document.getElementById('h-selection')?.scrollIntoView({ behavior: 'smooth' });
      }
    },
    'open-template': target => Panel.api('library/open', { path: 'templates/' + target.dataset.role + '.docx' }),
  };

  function input(target) {
    if (!target.dataset.role) return;
    state.document.role = target.value;
    const summary = document.getElementById('save-summary');
    if (summary) summary.textContent = saveSummary();
  }

  // Selection is read again when the pane gets the focus back: that is when the user has selected.
  async function focus() {
    if (!state.inWord || state.tab !== 'template' || !state.document) return;
    try {
      state.document.selection = await LB.word.selection();
      const box = document.querySelector('[data-derived="selection"]');
      const text = state.document.selection.text.trim();
      if (box) box.textContent = text ? `«${esc(clip(text))}»` : 'Ничего не выделено. Выделите текст в документе; панель увидит его, когда вернётся фокус.';
    } catch (error) { /* the document may be busy; the next refresh will read it */ }
  }

  Panel.views.template = {
    tab: 'template', nav: 'Шаблон', title: 'Настроить шаблон', render, actions, input, focus,
    snapshot: () => ({ inWord: state.inWord, document: state.document && { name: state.document.info.name, role: state.document.role, selection: state.document.selection.text.slice(0, 120),
      fields: fields().map(entry => ({ title: entry.title, tag: entry.tag, count: entry.count })), zone: state.document.controls.some(control => control.tag === ZONE), zoneNote: state.document.zoneCheck || null } }),
  };

  // ---- the catalogue of the library's templates ---------------------------------------------------------
  function catalogue() {
    const map = new Map();
    for (const [role, title] of Panel.ROLES) {
      const described = state.described[role];
      if (!described) continue;
      for (const field of described.fields) {
        const entry = map.get(field.tag) || { tag: field.tag, key: field.key, title: field.title, required: field.required, multiline: field.multiline, example: '', where: [], places: [] };
        entry.where.push(`${title} ×${field.count}`);
        entry.places.push({ role, ids: field.occurrences.map(item => item.id) });
        if (!entry.example) entry.example = field.example;
        map.set(field.tag, entry);
      }
    }
    const wanted = String(state.find || '').trim().toLowerCase();
    return [...map.values()].filter(entry => !wanted || entry.title.toLowerCase().includes(wanted)).sort((a, b) => a.title.localeCompare(b.title, 'ru'));
  }

  const listOf = rows => rows.length ? `<ul class="list">${rows.map(entry => `<li class="row" data-tag="${esc(entry.tag)}">
    <div class="row-main">
      <span class="title">${esc(entry.title)}</span>
      <span class="meta">${entry.example.trim() ? `Пример: «${esc(clip(entry.example))}» · ` : ''}${entry.where.join(', ')}</span>
      <div class="switches">
        ${LB.fields.WRITTEN.test(entry.key) ? '<span class="help">Заполняется программой из отмеченных прав</span>' : `<label class="switch"><input type="checkbox" data-flag="required" data-tag="${esc(entry.tag)}"${entry.required ? ' checked' : ''}><span>Обязательное</span></label>`}
        <label class="switch"><input type="checkbox" data-flag="multiline" data-tag="${esc(entry.tag)}"${entry.multiline ? ' checked' : ''}><span>Многострочное</span></label>
      </div>
    </div>
    <div class="row-tools">
      <button type="button" class="btn subtle small" data-action="locate" data-tag="${esc(entry.tag)}">Показать в документе</button>
      <button type="button" class="btn subtle small" data-action="relink" data-tag="${esc(entry.tag)}"${state.inWord ? '' : ' disabled'}>Связать выделение</button>
      <button type="button" class="btn subtle small" data-action="drop" data-tag="${esc(entry.tag)}">Удалить метку</button>
    </div>
  </li>`).join('')}</ul>` : '<p class="help">В библиотеке нет шаблонов с таким полем.</p>';

  // Whether the document open in Word is the library's template of that kind.
  const openIs = role => {
    const info = LB.word.info(), library = String(state.status.library || '').replace(/^\/private\//, '/');
    const path = decodeURIComponent(info.url.replace(/^file:\/\/(localhost)?/, '')).replace(/^\/private\//, '/');
    return path === `${library}/templates/${role}.docx`;
  };

  function renderFields() {
    const rows = catalogue(), templates = Panel.ROLES.filter(([role]) => state.described[role]).length;
    return `<div class="page-head"><h1>Поля документа</h1><p class="lead">Что попадает в документы. Список собран из шаблонов библиотеки${templates ? ` (${templates})` : ''}.</p></div>
      <div class="field"><label for="find">Найти поле</label><input id="find" type="search" data-find="1" value="${esc(state.find || '')}" placeholder="Название поля" autocomplete="off"></div>
      <div id="field-list">${listOf(rows)}</div>
      ${state.inWord ? '' : '<p class="help">Показать и связать выделение можно в Word: откройте панель внутри Word.</p>'}`;
  }

  // Changes to a field of the library are made in every template that has the field.
  async function saveTemplates(roles, warning) {
    const open = roles.find(role => state.inWord && openIs(role));
    for (const role of roles) {
      await Panel.write('templates/' + role + '.docx', await LB.edit.save(state.packages[role]));
      await Panel.loadTemplate(role);
    }
    state.built = null;
    Panel.libraryChanged();
    await Panel.recheck();
    if (warning) Panel.notify(warning + (open ? ` Шаблон сейчас открыт в Word: не сохраняйте его оттуда, иначе запись панели будет перезаписана.` : ''), 'success');
  }

  const fieldActions = {
    locate: async target => {
      const entry = catalogue().find(item => item.tag === target.dataset.tag);
      const place = entry.places.find(item => state.inWord && openIs(item.role)) || entry.places[0];
      if (state.inWord && openIs(place.role)) {
        const control = (await LB.word.controls()).find(item => item.tag === entry.tag);
        if (control) return LB.word.select(control.id);
      }
      await Panel.api('library/open', { path: 'templates/' + place.role + '.docx' });
      Panel.notify(`Шаблон ${genitive(place.role)} открыт в Word. Откройте в нём панель и нажмите «Показать в документе» ещё раз.`);
    },
    relink: async target => {
      const entry = catalogue().find(item => item.tag === target.dataset.tag);
      if (!(await LB.word.selection()).text.trim()) throw new LB.LbError('selection', 'Ничего не выделено. Выделите текст в документе и повторите.');
      await LB.word.wrap(entry.tag, entry.title);
      Panel.notify(`Выделение связано с полем «${entry.title}». Сохраните документ как шаблон, чтобы изменение попало в библиотеку.`, 'success', { tab: 'template', label: 'К шаблону' });
      await Panel.refreshDocument();
    },
    drop: async target => {
      const entry = catalogue().find(item => item.tag === target.dataset.tag);
      if (!await Panel.confirm({ title: `Удалить метку «${entry.title}»?`, text: `Метка снимется во всех шаблонах (${entry.where.join(', ')}), текст останется.`, ok: 'Удалить метку' })) return;
      const roles = entry.places.map(item => item.role).filter(role => LB.edit.removeTag(state.packages[role], entry.tag));
      await saveTemplates(roles, `Метка «${entry.title}» снята, текст остался на месте.`);
    },
  };

  // A letter in the search draws the list again and nothing else: the search keeps the focus.
  function fieldInput(target) {
    if (target.dataset.find == null) return;
    state.find = target.value;
    const list = document.getElementById('field-list');
    if (list) list.outerHTML = `<div id="field-list">${listOf(catalogue())}</div>`;
  }
  async function fieldChange(target) {
    if (!target.dataset.flag) return false;
    const tag = target.dataset.tag, flag = target.dataset.flag;
    const roles = Panel.ROLES.map(([role]) => role).filter(role => state.described[role] && state.described[role].fields.some(field => field.tag === tag));
    for (const role of roles) LB.edit.setProps(state.packages[role], tag, { [flag]: target.checked });
    await saveTemplates(roles);
    const what = { required: target.checked ? 'обязательное' : 'необязательное', multiline: target.checked ? 'многострочное' : 'в однострочное' }[flag];
    Panel.notify(`«${state.described[roles[0]].fields.find(field => field.tag === tag).title}» — теперь ${what}.`, 'success');
  }

  Panel.views.fields = {
    tab: 'fields', nav: 'Поля', title: 'Поля документа', render: renderFields, actions: fieldActions, input: fieldInput, change: fieldChange,
    snapshot: () => ({ fields: catalogue().map(entry => ({ title: entry.title, tag: entry.tag, where: entry.where, required: entry.required, multiline: entry.multiline })) }),
  };
})(typeof globalThis !== 'undefined' ? globalThis : this);
