// License Builder — the pane: how it starts, moves between its views and answers the user.
(function (root) {
  'use strict';
  const t = root.LBPanel.t;
  const LB = root.LB, Panel = root.LBPanel, state = Panel.state;
  const esc = Panel.esc, icon = Panel.icon;
  const ORDER = ['licence', 'fields', 'rights', 'template', 'sync'];
  const current = () => Panel.views[state.tab] || Panel.views.licence;
  const view = () => document.getElementById('view');

  // ---- drawing ------------------------------------------------------------------------------------------------
  function render() {
    const page = current();
    document.querySelectorAll('#tabs [data-tab-link]').forEach(link => {
      const on = link.dataset.tabLink === page.tab;
      link.setAttribute('aria-selected', on ? 'true' : 'false');
      link.tabIndex = on ? 0 : -1;
    });
    view().setAttribute('aria-labelledby', 'tab-' + page.tab);
    view().innerHTML = page.render();
    // What the user unfolded stays unfolded while the view is drawn again.
    for (const node of view().querySelectorAll('details')) node.open = (state.openDetails || []).includes(node.dataset.open || '');
    renderFoot();
  }
  Panel.render = render;
  // While a value is being typed only what follows from it is drawn again.
  Panel.renderDerived = () => { if (current().derived) current().derived(); renderFoot(); };

  function renderFoot() {
    const sync = Panel.views.sync.status(), chip = document.getElementById('foot-sync');
    chip.textContent = sync.label;
    chip.className = 'chip ' + ({ setup: '', local: 'warn', changed: 'warn', synced: 'ok', conflict: 'bad' }[sync.key] || '');
    chip.setAttribute('aria-label', t('Синхронизация') + ': ' + sync.label);
    document.getElementById('foot-library').textContent = state.status ? state.status.library : '';
  }
  Panel.renderFoot = renderFoot;

  Panel.renderNotice = () => {
    const box = document.getElementById('notice'), notice = state.notice;
    if (!notice) { box.hidden = true; box.innerHTML = ''; return; }
    const mark = { info: 'info', success: 'check', warning: 'warning', error: 'error' }[notice.kind] || 'info';
    box.hidden = false;
    box.className = 'notice ' + notice.kind;
    box.innerHTML = `${icon(mark)}<span>${esc(Panel.message(notice.message))}</span>${notice.action ? `<button type="button" class="link" data-action="notice-action">${esc(notice.action.label)}</button>` : ''}<button type="button" class="btn icon" data-action="dismiss" aria-label="${t('Закрыть сообщение')}">${icon('close')}</button>`;
  };

  // ---- moving between the views -----------------------------------------------------------------------------
  async function show(tab, quiet) {
    if (!Panel.views[tab]) return;
    const before = state.tab;
    // An error belongs to the view where it happened; it is not carried into the next one.
    if (before !== tab && state.notice && state.notice.kind === 'error') Panel.notify(null);
    state.tab = tab;
    if ((tab === 'template' || tab === 'fields') && state.inWord) {
      // The template view says itself what is wrong with the document; elsewhere it is a notice.
      await Panel.busy(async () => {
        try { await Panel.refreshDocument(); }
        catch (error) { state.readError = error.message; if (tab !== 'template') Panel.notify(error.message, 'error'); }
      });
    }
    if (tab === 'sync') await Panel.busy(() => Panel.tokenState().catch(error => Panel.notify(error.message, 'error')));
    render();
    if (!quiet && before !== tab) {
      const link = document.getElementById('tab-' + tab);
      if (link) link.focus();
      window.scrollTo(0, 0);
    }
  }
  Panel.show = show;

  // ---- what the user does --------------------------------------------------------------------------------------
  const report = error => { console.error(error); Panel.notify(error.message || String(error), 'error'); };

  document.addEventListener('click', async event => {
    const tab = event.target.closest('[data-tab-link]');
    if (tab) return show(tab.dataset.tabLink);
    const button = event.target.closest('[data-action]');
    if (!button || button.disabled) return;
    const action = button.dataset.action;
    if (action === 'dismiss') { Panel.notify(null); return; }
    if (action === 'notice-action') { const go = state.notice.action.tab; Panel.notify(null); return show(go); }
    if (action === 'go') return show(button.dataset.tab);
    if (action === 'retry') return start();
    const run = current().actions && current().actions[action];
    if (!run) return;
    await Panel.busy(async () => {
      try { if (await run(button, event) !== false) render(); }
      catch (error) { report(error); }
    });
  });

  document.addEventListener('input', event => {
    if (event.target.closest('#dialog')) return;
    if (current().input) current().input(event.target);
  });
  document.addEventListener('change', async event => {
    const target = event.target;
    if (target.closest('#dialog')) return;
    // The view says at once whether the change is its; what it does with it is waited for inside.
    const handled = current().change && current().change(target);
    if (!handled) return;
    await Panel.busy(async () => {
      try { if ((await handled) !== false) render(); }
      catch (error) { report(error); }
    });
  });
  // Sections stay as the user left them while the view is drawn again.
  document.addEventListener('toggle', event => {
    const node = event.target;
    if (!node.dataset || node.dataset.open == null) return;
    const open = new Set(state.openDetails || []);
    if (node.open) open.add(node.dataset.open); else open.delete(node.dataset.open);
    state.openDetails = [...open];
    // The text of a block is read when its place is unfolded, not for every listing.
    const place = node.querySelector('.blocktext');
    if (node.open && node.dataset.text && place && !place.textContent) {
      LB.docx.open(Panel.blockBytes(node.dataset.text)).then(pkg => { place.textContent = LB.docx.describeBlock(pkg).text || t('Блок пуст.'); }).catch(report);
    }
  }, true);
  // Coming back from the document is when a selection made in Word is worth reading again.
  window.addEventListener('focus', () => { if (current().focus) current().focus(); });

  // The views are reached with the arrow keys, as tabs are.
  document.getElementById('tabs').addEventListener('keydown', event => {
    const at = ORDER.indexOf(state.tab), step = event.key === 'ArrowRight' ? 1 : event.key === 'ArrowLeft' ? -1 : 0;
    if (!step) return;
    event.preventDefault();
    show(ORDER[(at + step + ORDER.length) % ORDER.length]);
  });

  // ---- starting ------------------------------------------------------------------------------------------------------
  function offline(error) {
    return `<div class="page-head"><h1>License Builder</h1></div>
      <div class="notice inline error">${icon('error')}<span><strong>${t('Помощник License Builder не отвечает.')}</strong><br>${t('Запустите приложение License Builder Helper из папки «Программы» и вернитесь сюда.')} ${esc(error.message)}</span></div>
      <div class="toolbar"><button type="button" class="btn primary" data-action="retry">${icon('refresh')}${t('Повторить')}</button></div>`;
  }

  let startupError;
  function drawHeader() {
    document.getElementById('tabs').innerHTML = ORDER.map(tab => `<button type="button" role="tab" id="tab-${tab}" data-tab-link="${tab}" aria-controls="view">${esc(t(Panel.views[tab].nav))}</button>`).join('');
    const connection = document.getElementById('connection');
    connection.textContent = startupError ? t('Помощник не отвечает') : !state.status ? t('Соединение…') : state.inWord ? 'Word' : t('Без Word');
    connection.title = startupError ? connection.textContent : state.inWord ? t('Панель открыта в Word и может размечать открытый документ.') : t('Панель открыта в браузере: документы собираются так же, разметка полей — только в Word.');
  }
  Panel.redrawLanguage = () => {
    drawHeader();
    if (startupError) { view().innerHTML = offline(startupError); return; }
    if (!state.status) return;
    if (state.notice?.kind === 'success') Panel.notify(null);
    const token = document.getElementById('sync-token')?.value;
    render();
    if (token && document.getElementById('sync-token')) document.getElementById('sync-token').value = token;
    Panel.renderNotice();
  };

  async function start() {
    startupError = null;
    Panel.language();
    drawHeader();
    const connection = document.getElementById('connection');
    connection.textContent = t('Соединение…');
    try {
      state.inWord = await LB.word.available();
      Panel.language();
      await Panel.load();
      drawHeader();
      await Panel.recheck();
      state.notice = null;
      render();
      connection.className = 'state on';
      if (state.status.selftest) Panel.selftest.start();
      if (state.settings.sync.auto) Panel.scheduleAutoSync();
    } catch (error) {
      startupError = error;
      drawHeader();
      connection.className = 'state';
      view().innerHTML = offline(error);
    }
  }

  // ---- the self-check in a real Word ----------------------------------------------------------------------------------
  // A script puts state/selftest.json into the library, hands the page the commands a user
  // would carry out and reads back what the page shows. Nothing else can drive the page.
  // The name of the document the pane is open in, as a file shows it.
  const documentName = () => {
    let raw = '';
    try { raw = LB.word.info().name; } catch (error) { return ''; }
    try { return decodeURIComponent(raw).normalize('NFC'); } catch (error) { return raw.normalize('NFC'); }
  };
  const selftest = Panel.selftest = {
    start() { document.getElementById('selftest').hidden = false; poll(); },
    stop() { document.getElementById('selftest').hidden = true; },
    async run(command) {
      const node = selector => { const found = document.querySelector(selector); if (!found) throw new Error(t('В панели нет элемента') + ': ' + selector); return found; };
      // A command is for the document it names. Every pane of this helper polls the same queue,
      // so the pane of another document, having got hold of it, does nothing.
      if (command.document && command.do !== 'state' && command.document !== documentName()) throw new Error(t('Команда адресована документу') + ' «' + command.document + '», ' + t('а эта панель открыта в') + ' «' + documentName() + '».');
      switch (command.do) {
        case 'tab': await show(command.name, true); return true;
        case 'click': node(command.selector).click(); return true;
        case 'set': {
          const target = node(command.selector);
          target.value = command.value;
          target.dispatchEvent(new Event('input', { bubbles: true }));
          return true;
        }
        case 'check': {
          const target = node(command.selector);
          target.checked = !!command.value;
          target.dispatchEvent(new Event('change', { bubbles: true }));
          return true;
        }
        case 'pick': {
          // An option of a list, chosen.
          const target = node(command.selector);
          target.value = command.value;
          target.dispatchEvent(new Event('change', { bubbles: true }));
          return true;
        }
        case 'wait': await new Promise(resolve => setTimeout(resolve, Math.min(command.ms || 500, 10000))); return true;
        case 'settle': await new Promise(resolve => setTimeout(resolve, 900)); await idle(); return true;
        case 'state': return snapshot();
        default: throw new Error(t('Неизвестная команда самопроверки') + ': ' + command.do);
      }
    },
  };
  function snapshot() {
    const dialog = document.getElementById('dialog');
    const open = dialog.open ? {
      title: dialog.querySelector('h2').textContent, text: dialog.querySelector('p') ? dialog.querySelector('p').textContent : '',
      fields: [...dialog.querySelectorAll('form [name]')].filter(node => node.type !== 'radio').map(node => ({ name: node.name, value: node.value, label: (dialog.querySelector(`label[for="${node.id}"]`) || {}).textContent || '' })),
      choices: [...dialog.querySelectorAll('input[type=radio]')].map(node => ({ value: node.value, checked: node.checked, text: node.parentElement.textContent.trim() })),
    } : null;
    return { tab: state.tab, inWord: state.inWord, busy: state.busy, readError: state.readError || null, document: state.inWord ? documentName() : '', notice: state.notice && { kind: state.notice.kind, message: state.notice.message }, dialog: open,
      view: current().snapshot ? current().snapshot() : null, checks: view().querySelectorAll('.issue').length };
  }
  // The pane is idle: nothing is being done for the user.
  // The pane waits for the user: nothing is being done, or a dialog is asking something.
  async function idle() {
    const waiting = () => !state.busy || document.getElementById('dialog').open;
    for (let waited = 0; !waiting() && waited < 15000; waited += 50) await new Promise(resolve => setTimeout(resolve, 50));
    if (!waiting()) throw new Error(t('Панель не закончила работу.'));
  }
  async function poll() {
    try {
      const reply = await Panel.api('selftest/pull', { document: documentName(), inWord: state.inWord });
      if (reply.command) {
        let result;
        try { result = { id: reply.command.id, ok: true, value: await selftest.run(reply.command) }; }
        catch (error) { result = { id: reply.command.id, ok: false, error: String(error.message || error) }; }
        await Panel.api('selftest/post', result);
      }
    } catch (error) { if (error.code === 'missing') return selftest.stop(); }
    setTimeout(poll, 400);
  }

  window.addEventListener('DOMContentLoaded', start);
})(typeof globalThis !== 'undefined' ? globalThis : this);
