// License Builder — the «Лицензия» view: the licence form, the chosen rights, the checks and the build.
(function (root) {
  'use strict';
  const LB = root.LB, Panel = root.LBPanel, state = Panel.state;
  const esc = Panel.esc, icon = Panel.icon;

  const PLACEHOLDERS = {
    NUMBER: 'СТФ-2026-001', DATE: '2 декабря 2026 года', INVOICE_NUMBER: 'СФ-2026-001', INVOICE_DATE: '03.12.2026', ACT_DATE: '15.12.2026', CITY: 'Минск',
    FONT_NAME: 'Example Sans', LICENSE_SCOPE: 'Базовая (offline) + Веб (offline)', LICENSEE: 'ООО «Ромашка»', LICENSEE_REPRESENTATIVE: 'директора Иванова Ивана Ивановича',
    LICENSEE_AUTHORITY: 'Устава', AMOUNT: '1200,00',
  };
  const field = key => (state.model.fields || []).find(entry => entry.key === key);
  const problemOf = key => state.asked || state.touched.has(key) ? (state.verdict && state.verdict.errors || []).find(issue => issue.key === key && issue.code === 'field') : undefined;
  const helpOf = (entry, problem) => problem ? problem.message : [entry.hint, entry.where.length ? 'В документах: ' + entry.where.join(', ') : ''].filter(Boolean).join(' · ');
  const replace = (id, html) => { const node = document.getElementById(id); if (node) node.outerHTML = html; };

  // One value of the form, or the computed one the program writes.
  function control(entry) {
    const id = 'f-' + entry.key, value = state.form.values[entry.key] || '', problem = problemOf(entry.key);
    const name = `<label for="${id}">${esc(entry.label)}</label>${entry.required ? '' : '<span class="optional">необязательно</span>'}`;
    const help = `<p class="help${problem ? ' is-error' : ''}" id="${id}-help">${esc(helpOf(entry, problem))}</p>`;
    const attributes = `id="${id}" data-value="${esc(entry.key)}" aria-describedby="${id}-help"`;
    if (entry.kind === 'computed') {
      return `<div class="field" data-box="${esc(entry.key)}">${name}<output id="${id}" class="output">${esc(words())}</output>${help}</div>`;
    }
    if (entry.kind === 'multiline') {
      return `<div class="field wide" data-box="${esc(entry.key)}">${name}<textarea ${attributes} rows="3"${problem ? ' aria-invalid="true"' : ''}>${esc(value)}</textarea>${help}</div>`;
    }
    return `<div class="field" data-box="${esc(entry.key)}">${name}<input ${attributes} type="text" value="${esc(value)}" placeholder="${esc(PLACEHOLDERS[entry.key] || '')}"${problem ? ' aria-invalid="true"' : ''}>${help}</div>`;
  }

  // The sum in words as the program writes it, without what a template puts around it.
  const words = () => state.verdict && state.verdict.review && state.verdict.review.total.words || 'Заполните сумму';

  function section(part) {
    return `<section class="section" aria-labelledby="h-${part.id}"><div class="section-head"><h2 id="h-${part.id}">${esc(part.title)}</h2></div>${part.fields.map(control).join('')}</section>`;
  }

  // ---- the rights -----------------------------------------------------------------------------------------
  const chosen = () => LB.rights.active(state.catalogue).filter(item => state.form.rights.includes(item.id));

  function pick(item) {
    const at = state.form.rights.indexOf(item.id), on = at >= 0, last = state.form.rights.length - 1;
    return `<li class="pick${on ? ' on' : ''}">
      <input type="checkbox" id="r-${esc(item.id)}" data-right="${esc(item.id)}"${on ? ' checked' : ''}>
      <label for="r-${esc(item.id)}"><span class="title">${esc(item.title)}</span>${item.description ? `<span class="desc">${esc(item.description)}</span>` : ''}</label>
      <details class="more inline" data-open="right-${esc(item.id)}" data-text="${esc(item.file)}"><summary>Текст</summary><div class="blocktext"></div></details>
      ${on ? `<span class="pick-tools">
        <span class="order" title="Порядок в статье 3" aria-label="Порядок в статье 3: ${at + 1}">${at + 1}</span>
        <button type="button" class="btn icon" data-action="right-up" data-id="${esc(item.id)}" aria-label="Выше"${at === 0 ? ' disabled' : ''}>${icon('up')}</button>
        <button type="button" class="btn icon" data-action="right-down" data-id="${esc(item.id)}" aria-label="Ниже"${at === last ? ' disabled' : ''}>${icon('down')}</button>
        <span class="meta">порядок в статье 3</span>
      </span>` : ''}
    </li>`;
  }
  function rightsSection() {
    const list = LB.rights.active(state.catalogue), marked = chosen().length;
    return `<section class="section" aria-labelledby="h-rights">
      <div class="section-head"><h2 id="h-rights">Права</h2><span class="meta">${marked ? `отмечено: ${marked}` : ''}</span></div>
      ${list.length ? `<ul class="list">${list.map(pick).join('')}</ul>` : '<p class="help">В базе прав нет блоков. Добавьте DOCX со статьёй 3.</p>'}
      <p class="help">Отмеченные блоки попадают в статью 3 договора друг за другом; порядок меняют кнопки ↑ и ↓.</p>
      <button type="button" class="btn subtle" data-action="go" data-tab="rights">Открыть базу прав</button>
    </section>`;
  }

  function sumSection() {
    return `<section class="section" aria-labelledby="h-sum">
      <div class="section-head"><h2 id="h-sum">Сумма</h2></div>
      <div class="field"><label for="currency">Валюта</label><select id="currency" data-currency="1">
        ${Object.values(LB.CURRENCIES).map(currency => `<option value="${currency.code}"${state.form.currency === currency.code ? ' selected' : ''}>${esc(currency.label)}</option>`).join('')}
      </select></div>
      ${field('AMOUNT') ? control(field('AMOUNT')) : ''}${field('AMOUNT_WORDS') ? control(field('AMOUNT_WORDS')) : ''}
    </section>`;
  }

  // What new forms start from; the licensor is named by the templates themselves.
  function defaultsBlock() {
    const settings = state.settings;
    return `<details class="more"><summary>Значения по умолчанию</summary>
      <div class="field"><label for="s-city">Город</label><input id="s-city" data-setting="city" value="${esc(settings.city)}"></div>
      <div class="field wide"><label for="s-licensor">Реквизиты лицензиара</label><textarea id="s-licensor" data-setting="licensor.requisites" rows="4">${esc(settings.licensor.requisites)}</textarea></div>
      <div class="field wide"><label for="s-licensee">Заготовка реквизитов лицензиата</label><textarea id="s-licensee" data-setting="licenseeRequisitesTemplate" rows="3">${esc(settings.licenseeRequisitesTemplate)}</textarea></div>
      <div class="grid2">
        <div class="field"><label for="s-currency">Валюта по умолчанию</label><select id="s-currency" data-setting="currency">${Object.values(LB.CURRENCIES).map(currency => `<option value="${currency.code}"${settings.currency === currency.code ? ' selected' : ''}>${esc(currency.code)}</option>`).join('')}</select></div>
        <div class="field"><label for="s-font">Основной текст, пт</label><input id="s-font" data-setting="bodyFontSize" inputmode="numeric" value="${esc(settings.bodyFontSize)}"></div>
      </div>
      <p class="help">Новые формы берут город, валюту и реквизиты отсюда. Основной текст собранных документов приводится к этому размеру.</p>
      <button type="button" class="btn" data-action="save-settings">Сохранить настройки</button>
    </details>`;
  }

  // ---- checks and build -----------------------------------------------------------------------------------
  const issue = (item, kind) => `<li class="issue ${kind}">${icon(kind === 'error' ? 'error' : 'warning')}<span>${esc(item.message)}${item.key && document.getElementById('f-' + item.key) ? ` <button type="button" class="link" data-action="goto" data-key="${esc(item.key)}">Показать</button>` : ''}</span></li>`;
  const verdicts = () => state.verdict ? { errors: state.verdict.errors, warnings: state.verdict.warnings } : { errors: [], warnings: [] };
  const label = () => {
    if (!state.verdict || checking) return 'Проверка…';
    const { errors, warnings } = verdicts();
    if (errors.length) return errors.every(issue => issue.code === 'field') ? `Не заполнено: ${errors.length}` : `Ошибок: ${errors.length}`;
    return warnings.length ? `Предупреждений: ${warnings.length}` : 'Готово к сборке';
  };
  const tone = () => !state.verdict || checking ? '' : verdicts().errors.length ? verdicts().errors.every(issue => issue.code === 'field') ? 'warn' : 'bad' : verdicts().warnings.length ? 'warn' : 'ok';
  let checking = false;

  function checkSection() {
    const { errors, warnings } = verdicts();
    return `<section class="section" id="check" aria-labelledby="h-check">
      <div class="section-head"><h2 id="h-check">Проверка</h2><span class="chip ${tone()}">${esc(label())}</span></div>
      ${errors.length || warnings.length ? `<ul class="issues">${errors.map(item => issue(item, 'error')).join('')}${warnings.map(item => issue(item, 'warning')).join('')}</ul>`
        : `<p class="help">${state.verdict ? 'Всё заполнено и согласовано.' : ''}</p>`}
      <p class="help">Проверяется, всё ли заполнено и согласовано между документами. Юридическую оценку программа не делает.</p>
      <button type="button" class="btn" data-action="recheck">${icon('refresh')}Проверить ещё раз</button>
    </section>`;
  }

  function reviewBlock(review) {
    const amount = field('AMOUNT'), total = review.total;
    return `<div class="review">
      <dl class="facts">
        <div><dt>Права</dt><dd>${review.rights.map(esc).join('<br>')}</dd></div>
        <div><dt>Название лицензии</dt><dd>${esc(review.scope)}</dd></div>
        <div><dt>Итого</dt><dd>${esc(amount ? amount.value : total.amount)} ${esc(total.currency)}<br><span class="muted">${esc(total.words)}</span></dd></div>
        <div><dt>Документы</dt><dd>${review.documents.map(document => `<span class="doc">${icon('document')}${esc(document.title)}${document.blocks != null ? ` · статья 3: блоков ${document.blocks}` : ''}</span>`).join('')}</dd></div>
        <div><dt>Папка</dt><dd>output/${esc(state.verdict.folder)}</dd></div>
      </dl>
      <details class="more"><summary>Поля как они будут записаны (${review.fields.length})</summary>
        <dl class="facts">${review.fields.map(entry => `<div><dt>${esc(entry.label)}</dt><dd>${esc(entry.value).replace(/\n/g, '<br>')}</dd></div>`).join('')}</dl>
      </details>
      <button type="button" class="btn primary" data-action="build">${icon('document')}Собрать документы</button>
    </div>`;
  }

  function buildSection() {
    const review = state.verdict && state.verdict.ok ? state.verdict.review : null, built = state.built;
    return `<section class="section" id="build" aria-labelledby="h-build">
      <div class="section-head"><h2 id="h-build">Сборка</h2></div>
      ${built ? `<div class="result">${icon('check')}<div><p><strong>Собраны: ${built.documents.map(esc).join(', ')}</strong></p><p class="help">Папка: ${esc(built.folder)}</p><p class="help">${built.opened === false ? 'Документы лежат в папке библиотеки.' : 'Документы открыты в Word.'}</p><button type="button" class="btn" data-action="show-folder">${icon('folder')}Показать папку</button></div></div>` : ''}
      ${review ? reviewBlock(review) : `<p class="help">${state.verdict ? 'Проверка не пройдена: сначала устраните то, что перечислено выше.' : ''}</p>`}
    </section>`;
  }

  const bar = () => `<div class="bar" id="bar"><span class="chip ${tone()}">${esc(label())}</span><button type="button" class="btn primary" data-action="prepare">Собрать</button></div>`;

  function render() {
    const parts = state.model ? state.model.sections.filter(part => part.id !== 'sum') : [];
    const missing = ['contract', 'invoice', 'act'].filter(role => !state.described[role]);
    return `
      <div class="page-head"><h1>Лицензия</h1><p class="lead">Заполните данные лицензии, отметьте права и соберите договор, счёт и акт.</p>
        <button type="button" class="link" data-action="clear-form">Очистить форму</button></div>
      ${missing.length ? `<div class="notice inline error">${icon('error')}<span>${missing.includes('contract') ? 'В библиотеке нет шаблона договора.' : 'Не подключены шаблоны: ' + missing.map(role => Panel.ROLES.find(item => item[0] === role)[1].toLowerCase()).join(', ') + ' — эти документы не будут собраны.'} <button type="button" class="link" data-action="go" data-tab="template">Настроить шаблон</button></span></div>` : ''}
      ${!state.model ? '<p class="help">Собираем поля формы…</p>' : parts.map(part => section(part) + (part.id === 'licensor' ? defaultsBlock() : '')).join('')}
      ${rightsSection()}
      ${sumSection()}
      ${checkSection()}
      ${buildSection()}
      ${bar()}`;
  }

  // Only what follows from the values is drawn again while a value is being typed.
  function derived() {
    if (!document.getElementById('bar')) return;
    for (const box of document.querySelectorAll('[data-box]')) {
      const entry = field(box.dataset.box);
      if (!entry) continue;
      const problem = problemOf(entry.key), help = box.querySelector('.help');
      if (help) { help.textContent = helpOf(entry, problem); help.classList.toggle('is-error', !!problem); }
      const input = box.querySelector('input, textarea');
      if (input) input.setAttribute('aria-invalid', problem ? 'true' : 'false');
      const output = box.querySelector('output');
      if (output) output.textContent = words();
    }
    replace('check', checkSection());
    replace('build', buildSection());
    replace('bar', bar());
  }

  const moveTo = id => { const node = document.getElementById(id); if (node) { node.scrollIntoView({ behavior: 'smooth', block: 'start' }); (node.querySelector('input, textarea') || node).focus({ preventScroll: true }); } };

  const actions = {
    'right-up': target => move(target.dataset.id, -1),
    'right-down': target => move(target.dataset.id, 1),
    recheck: async () => { state.asked = true; checking = true; Panel.render(); await Panel.recheck(); checking = false; Panel.render(); },
    prepare: () => {
      // Asking marks what is missing, right where it is missing.
      state.asked = true;
      Panel.renderDerived();
      if (!state.verdict) return false;
      if (state.verdict.ok) { moveTo('build'); const button = document.querySelector('[data-action="build"]'); if (button) button.focus({ preventScroll: true }); }
      else moveTo('check');
      return false;
    },
    build: async () => {
      state.asked = true;
      const result = await LB.assemble.run(await Panel.input());
      state.verdict = result;
      if (!result.ok) throw new LB.LbError('build', 'Документы не собраны: посмотрите раздел «Проверка».');
      const number = Panel.fileName(state.form.values.NUMBER);
      const files = result.documents.map(document => ({ name: [document.title, number].filter(Boolean).join(' ') + '.docx', content: Panel.encode(document.bytes) }));
      const reply = await Panel.api('library/output', { folder: result.folder, files, open: true });
      // The helper says whether it opened the documents: one started by a script only writes them.
      state.built = { folder: 'output/' + result.folder, documents: result.documents.map(document => document.title), opened: reply.opened !== false };
      Panel.notify(`Собраны: ${state.built.documents.join(', ')}. ${state.built.opened ? 'Они открыты в Word.' : 'Они лежат в папке библиотеки.'}`, 'success');
    },
    'show-folder': target => Panel.api('library/open', { dir: state.built.folder, reveal: true }),
    goto: target => { moveTo('f-' + target.dataset.key); return false; },
    'clear-form': async () => {
      if (!await Panel.confirm({ title: 'Очистить форму?', text: 'Значения полей и отмеченные права сбросятся. Шаблоны, база прав и настройки останутся.', ok: 'Очистить' })) return;
      state.form = LB.fields.blankForm(state.settings);
      state.built = null;
      state.touched = new Set();
      state.asked = false;
      await Panel.writeJSON(Panel.FORM, state.form);
      await Panel.recheck();
    },
    'save-settings': async () => {
      const draft = state.settingsDraft, size = Number(draft.bodyFontSize);
      if (!(size >= 8 && size <= 16)) throw new LB.LbError('settings', 'Размер основного текста должен быть от 8 до 16 пунктов.');
      await Panel.writeJSON(Panel.SETTINGS, draft);
      state.settings = JSON.parse(JSON.stringify(draft));
      Panel.libraryChanged();
      Panel.notify('Настройки сохранены.', 'success');
    },
  };

  function move(id, step) {
    const rights = state.form.rights.slice(), at = rights.indexOf(id), to = at + step;
    if (at < 0 || to < 0 || to >= rights.length) return;
    [rights[at], rights[to]] = [rights[to], rights[at]];
    state.form.rights = rights;
    Panel.saveForm();
    Panel.recheck().then(() => Panel.render());
  }

  function input(target) {
    if (target.dataset.value) { state.form.values[target.dataset.value] = target.value; state.touched.add(target.dataset.value); }
    else if (target.dataset.currency) state.form.currency = target.value;
    else if (target.dataset.setting) {
      const draft = state.settingsDraft = state.settingsDraft || JSON.parse(JSON.stringify(state.settings));
      const [name, inner] = target.dataset.setting.split('.');
      const value = target.dataset.setting === 'bodyFontSize' ? Number(target.value) : target.value;
      if (inner) draft[name][inner] = value; else draft[name] = value;
      return;
    }
    Panel.saveForm();
    Panel.scheduleCheck();
  }

  Panel.views.licence = {
    tab: 'licence', nav: 'Лицензия', title: 'Лицензия',
    render, derived, actions, input,
    async change(target) {
      if (!target.dataset.right) return false;
      const rights = state.form.rights.filter(id => id !== target.dataset.right);
      if (target.checked) rights.push(target.dataset.right);
      state.form.rights = rights;
      state.built = null;
      Panel.saveForm();
      await Panel.recheck();
    },
    snapshot: () => ({
      form: { currency: state.form.currency, values: { ...state.form.values }, rights: state.form.rights.slice() },
      verdict: state.verdict && { ok: state.verdict.ok, errors: state.verdict.errors.map(item => item.message), warnings: state.verdict.warnings.map(item => item.message), folder: state.verdict.folder },
      built: state.built, sections: state.model ? state.model.sections.map(part => part.title) : [],
    }),
  };
})(typeof globalThis !== 'undefined' ? globalThis : this);
