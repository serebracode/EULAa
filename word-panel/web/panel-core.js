// License Builder — the pane in Word: what every part of it shares.
// The pane talks to License Builder Helper on this computer and to nothing else. The helper
// serves the page, keeps the library and holds the GitHub token; the program itself is here.
(function (root) {
  'use strict';
  const t = root.LBPanel.t;
  const LB = root.LB;
  const Panel = root.LBPanel = root.LBPanel || {};
  Panel.views = Panel.views || {};

  // The name of each kind of document, and the same name for "шаблон …".
  const ROLES = [['contract', 'Договор', 'договора'], ['invoice', 'Счёт', 'счёта'], ['act', 'Акт', 'акта']];
  const FORM = 'state/form.json', SYNC = 'state/sync.json', SETTINGS = 'state/settings.json', CATALOGUE = 'rights/catalogue.json';

  const state = Panel.state = {
    tab: 'licence', status: null, offline: null, inWord: false, busy: 0, notice: null,
    settings: null, catalogue: null, templates: {}, packages: {}, described: {}, blocks: new Map(),
    form: null, model: null, verdict: null, built: null, document: null,
    sync: null, syncPlan: null, syncDirty: false,
    // What the user has typed in, and whether a check was asked for: a field is shown as wrong
    // only after one of the two, never on sight.
    touched: new Set(), asked: false, readError: null,
    // Whether the user has written anything of the GitHub address: only then is it judged.
    syncTouched: false,
  };

  // ---- the helper ------------------------------------------------------------------------------------------
  async function api(path, body) {
    let response;
    try { response = await fetch('/api/' + path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}) }); }
    catch (error) { throw new LB.LbError('offline', t('Помощник License Builder не отвечает.')); }
    let reply;
    try { reply = await response.json(); }
    catch (error) { throw new LB.LbError('helper', t('Помощник ответил иначе, чем ждёт панель (HTTP') + ' ' + response.status + ').'); }
    if (!response.ok || reply.ok === false) throw new LB.LbError(reply.code || 'helper', reply.error || t('Помощник не выполнил запрос.'));
    return reply;
  }
  const encode = bytes => { let text = ''; for (let at = 0; at < bytes.length; at += 8192) text += String.fromCharCode(...bytes.subarray(at, at + 8192)); return btoa(text); };
  const decode = text => Uint8Array.from(atob(text), char => char.charCodeAt(0));
  const read = async path => decode((await api('library/read', { path })).content);
  const write = (path, bytes) => api('library/write', { path, content: encode(bytes) });
  const toText = bytes => new TextDecoder().decode(bytes);
  const toBytes = text => new TextEncoder().encode(text);
  const missing = error => { if (error.code === 'missing') return null; throw error; };
  const readJSON = async path => { const bytes = await read(path).catch(missing); return bytes ? JSON.parse(toText(bytes)) : null; };
  const writeJSON = (path, value) => write(path, toBytes(JSON.stringify(value, null, 1) + '\n'));
  Panel.blankSettings = () => ({ schema: 'licensebuilder/settings/1', currency: 'BYN', city: '', bodyFontSize: 11, licensor: { name: '', requisites: '' }, licenseeRequisitesTemplate: '', sync: { repo: '', branch: '', auto: false } });

  // ---- the library ------------------------------------------------------------------------------------------------
  async function loadTemplate(role) {
    const bytes = await read('templates/' + role + '.docx').catch(missing);
    if (!bytes) { delete state.templates[role]; delete state.packages[role]; delete state.described[role]; return; }
    state.templates[role] = bytes;
    state.packages[role] = await LB.docx.open(bytes);
    state.described[role] = LB.docx.describeTemplate(state.packages[role]);
  }

  // What the library holds; called again after a sync brought files in.
  async function reloadLibrary() {
    const saved = await readJSON(SETTINGS);
    state.settings = { ...Panel.blankSettings(), ...(saved || {}), licensor: { ...Panel.blankSettings().licensor, ...(saved && saved.licensor || {}) }, sync: { repo: '', branch: '', auto: false, ...(saved && saved.sync || {}) } };
    state.catalogue = LB.rights.normalize((await readJSON(CATALOGUE)) || LB.rights.blank());
    for (const [role] of ROLES) await loadTemplate(role);
    state.blocks = new Map();
  }
  Panel.loadTemplate = loadTemplate;
  Panel.reloadLibrary = reloadLibrary;

  async function load() {
    state.status = await api('status');
    await reloadLibrary();
    state.form = LB.fields.normalizeForm(await readJSON(FORM), state.settings);
    state.sync = LB.sync.normalizeState(await readJSON(SYNC));
    state.model = null;
    state.verdict = null;
    state.built = null;
    state.offline = null;
  }
  Panel.load = load;

  // The bytes of a rights block, read once and read again after the file changes.
  async function blockBytes(file) {
    if (!state.blocks.has(file)) state.blocks.set(file, await read('rights/' + file));
    return state.blocks.get(file);
  }
  Panel.blockBytes = blockBytes;
  Panel.dropBlock = file => state.blocks.delete(file);

  // What the rights are that the form names, each with the bytes of its file.
  Panel.chosen = async () => {
    const chosen = LB.rights.selection(state.catalogue, state.form.rights);
    const blocks = [];
    for (const item of chosen.blocks) blocks.push({ item, bytes: await blockBytes(item.file) });
    return { ...chosen, blocks };
  };
  Panel.input = async () => ({ templates: state.templates, blocks: (await Panel.chosen()).blocks, form: state.form, settings: state.settings });

  // The check the pane runs while the form changes: the same assembly as a build, without building.
  let checking = null;
  Panel.recheck = () => {
    if (!checking) checking = (async () => {
      try { state.verdict = await LB.assemble.run(await Panel.input(), 'check'); state.model = state.verdict.model; }
      catch (error) { state.verdict = { ok: false, errors: [{ code: error.code || 'check', message: error.message }], warnings: [], review: null, model: state.model }; }
      finally { checking = null; }
      return state.verdict;
    })();
    return checking;
  };
  // While a letter is being typed the form itself stays as it is; only what follows from the
  // values is drawn again.
  let checkTimer = null;
  Panel.scheduleCheck = () => { clearTimeout(checkTimer); checkTimer = setTimeout(() => Panel.recheck().then(() => Panel.renderDerived()), 250); };

  // The form stays on this computer between sessions; it is never synchronised.
  let formTimer = null;
  Panel.saveForm = () => {
    clearTimeout(formTimer);
    formTimer = setTimeout(() => writeJSON(FORM, { ...state.form, updatedAt: LB.nowISO() }).catch(error => Panel.notify(error.message, 'error')), 500);
  };

  // After anything of the library changes: what GitHub holds is no longer what is here.
  Panel.libraryChanged = () => {
    state.syncDirty = true;
    if (state.settings && state.settings.sync && state.settings.sync.auto && Panel.scheduleAutoSync) Panel.scheduleAutoSync();
    Panel.renderFoot();
  };

  // ---- what the page shows -------------------------------------------------------------------------------------
  Panel.busy = async work => {
    state.busy++;
    document.body.setAttribute('aria-busy', 'true');
    try { return await work(); }
    finally { state.busy--; if (!state.busy) document.body.removeAttribute('aria-busy'); }
  };

  Panel.notify = (message, kind = 'info', action = null) => {
    state.notice = message ? { message: String(message), kind, action } : null;
    Panel.renderNotice();
  };

  const ICONS = {
    plus: 'M8 3.5v9M3.5 8h9',
    up: 'M4 10l4-4 4 4',
    down: 'M4 6l4 4 4-4',
    right: 'M6 4l4 4-4 4',
    eye: 'M1.5 8s2.4-4.5 6.5-4.5S14.5 8 14.5 8 12 12.5 8 12.5 1.5 8 1.5 8zM8 6.3a1.7 1.7 0 100 3.4 1.7 1.7 0 000-3.4z',
    pencil: 'M10.5 2.8l2.7 2.7L6.2 12.5l-3.4.7.7-3.4zM9.3 4l2.7 2.7',
    archive: 'M2 3.5h12v3H2zM3.5 6.5v6h9v-6M6.5 8.7h3',
    restore: 'M3 7.5h8.5M8.5 4.5l3 3-3 3M13 2.5v11',
    folder: 'M1.5 4.2a1 1 0 011-1h3.2l1.5 1.6h6.3a1 1 0 011 1v6.5a1 1 0 01-1 1h-11a1 1 0 01-1-1z',
    refresh: 'M13.3 8a5.3 5.3 0 11-1.5-3.7M13.3 2.5v3.2h-3.2',
    link: 'M6.6 9.4l2.8-2.8M5.2 7.4l-1.5 1.5a2.6 2.6 0 003.7 3.7l1.4-1.4M10.8 8.6l1.5-1.5a2.6 2.6 0 00-3.7-3.7L7.2 3.8',
    check: 'M3 8.5l3.2 3.2L13 4.8',
    warning: 'M8 2.6l6 10.9H2zM8 6.7v3M8 11.9v.1',
    error: 'M4 4l8 8M12 4l-8 8',
    info: 'M8 7.4v4.1M8 4.7v.1M8 1.7a6.3 6.3 0 100 12.6A6.3 6.3 0 008 1.7z',
    sync: 'M2.2 6.3A6 6 0 0112.4 4M13.8 2.5V6h-3.5M13.8 9.7a6 6 0 01-10.2 2.3M2.2 13.5V10h3.5',
    key: 'M10.7 2.6a2.7 2.7 0 00-2.5 3.8L2.5 12v1.5H4v-1.2h1.2V11h1.2l1.5-1.5a2.7 2.7 0 103-6.8zM11.3 5.2v.1',
    document: 'M4 1.5h5l3.5 3.5v9.5H4zM9 1.5V5h3.5',
    scissor: 'M9.5 5.5L4 11.6M9.7 10.4L4.2 4.5M11.3 3.2a1.7 1.7 0 100 3.4 1.7 1.7 0 000-3.4zM11.3 9.4a1.7 1.7 0 100 3.4 1.7 1.7 0 000-3.4z',
    upload: 'M3 10.5v3h10v-3M8 10.5v-7M5 6.2l3-3 3 3',
    download: 'M3 10.5v3h10v-3M8 3v7.2M5 7.4l3 3 3-3',
    trash: 'M3 4.5h10M6.5 4.3v-2h3v2M4.6 4.7l.5 8.8h5.8l.5-8.8',
    search: 'M10.8 10.8l3.2 3.2M3 7a4 4 0 108 0 4 4 0 00-8 0z',
    close: 'M4 4l8 8M12 4l-8 8',
    word: 'M10.5 4.5l1.6 7 1.6-7M2 4.5l1.9 7 1.7-5.6 1.7 5.6 1.9-7',
  };
  const icon = (name, size = 16) => `<svg class="icon" width="${size}" height="${size}" viewBox="0 0 16 16" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="${ICONS[name] || ''}"/></svg>`;
  Panel.icon = icon;
  Panel.esc = value => String(value == null ? '' : value).replace(/[&<>"']/g, char => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[char]));
  Panel.day = value => { const date = new Date(value); return isNaN(date) ? '—' : date.toLocaleDateString('ru-RU'); };
  Panel.when = value => { const date = new Date(value); return isNaN(date) ? '—' : date.toLocaleString('ru-RU', { day: 'numeric', month: 'numeric', year: 'numeric', hour: '2-digit', minute: '2-digit' }); };
  // A name a file may carry on any system.
  Panel.fileName = value => String(value || '').replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim();

  // A dialog with a few fields, or a question. Answers what was filled in, or null when left.
  Panel.form = options => new Promise(resolve => {
    const dialog = document.getElementById('dialog');
    const field = item => {
      const id = 'd-' + item.name, common = `id="${id}" name="${item.name}"${item.required ? ' required' : ''}`;
      const control = item.type === 'textarea' ? `<textarea ${common} rows="3" placeholder="${Panel.esc(item.placeholder || '')}">${Panel.esc(item.value || '')}</textarea>`
        : item.type === 'select' ? `<select ${common}>${(item.options || []).map(option => `<option value="${Panel.esc(option.value)}"${option.value === item.value ? ' selected' : ''}>${Panel.esc(option.label)}</option>`).join('')}</select>`
        : `<input ${common} type="${item.type || 'text'}" value="${Panel.esc(item.value || '')}" placeholder="${Panel.esc(item.placeholder || '')}"${item.type === 'password' ? ' autocomplete="off" spellcheck="false"' : ''}>`;
      return `<div class="field">${item.type === 'radio' ? `<span class="label">${Panel.esc(item.label)}</span><div class="choices" role="radiogroup" aria-label="${Panel.esc(item.label)}">${(item.options || []).map(option => `<label class="choice"><input type="radio" name="${item.name}" value="${Panel.esc(option.value)}"${option.value === item.value ? ' checked' : ''}><span>${Panel.esc(option.label)}${option.note ? `<small>${Panel.esc(option.note)}</small>` : ''}</span></label>`).join('')}</div>`
        : `<label for="${id}">${Panel.esc(item.label)}</label>${control}`}${item.hint ? `<p class="help">${Panel.esc(item.hint)}</p>` : ''}</div>`;
    };
    dialog.innerHTML = `<form method="dialog" novalidate="">
      <h2>${Panel.esc(options.title)}</h2>
      ${options.text ? `<p>${Panel.esc(options.text)}</p>` : ''}
      ${options.list ? options.list : ''}
      ${(options.fields || []).map(field).join('')}
      <p class="dialog-error" role="alert"></p>
      <div class="dialog-actions"><button type="submit" value="cancel" class="btn">${Panel.esc(options.cancel || t('Отмена'))}</button>${options.ok === false ? '' : `<button type="submit" value="ok" class="btn primary">${Panel.esc(options.ok || t('ОК'))}</button>`}</div>
    </form>`;
    const form = dialog.querySelector('form');
    let settled = false;
    // Left with Escape. The "close" event is not listened to: it comes a moment after the dialog
    // is closed, and would close a dialog opened at that moment, as one question follows another.
    const left = () => done(null);
    const done = value => {
      if (settled) return;
      settled = true;
      dialog.removeEventListener('cancel', left);
      dialog.close();
      resolve(value);
    };
    dialog.addEventListener('cancel', left);
    form.addEventListener('submit', event => {
      if (!event.submitter || event.submitter.value !== 'ok') { done(null); return; }
      const values = {};
      for (const item of options.fields || []) {
        const input = form.elements.namedItem(item.name);
        const radios = [...form.querySelectorAll(`[name="${item.name}"]`)];
        values[item.name] = item.type === 'radio' ? (radios.find(node => node.checked) || {}).value || '' : input.value;
      }
      const invalid = (options.fields || []).find(item => item.required && item.type !== 'radio' && !String(values[item.name]).trim());
      event.preventDefault();
      if (invalid) {
        // What is wrong is said inside the dialog: the page behind it cannot be seen.
        form.querySelector('.dialog-error').textContent = `${t('Заполните поле')} «${invalid.label}».`;
        form.elements.namedItem(invalid.name).focus();
        return;
      }
      done(values);
    });
    dialog.setAttribute('data-wide', options.wide ? 'true' : 'false');
    dialog.showModal();
    const first = form.querySelector('input:not([type=radio]), textarea, select');
    if (first) first.focus(); else form.querySelector('.primary')?.focus();
  });
  Panel.confirm = options => Panel.form({ ...options, fields: [] }).then(values => values !== null);

  Object.assign(Panel, { api, encode, decode, read, write, toText, toBytes, readJSON, writeJSON, ROLES, FORM, SYNC, SETTINGS, CATALOGUE });
})(typeof globalThis !== 'undefined' ? globalThis : this);
