// License Builder — the «Синхронизация» view: an optional copy of the library in a GitHub
// repository of its own. Nothing leaves this computer but by the button; a file changed on both
// sides is shown and waits for a choice.
(function (root) {
  'use strict';
  const t = root.LBPanel.t;
  const LB = root.LB, Panel = root.LBPanel, state = Panel.state;
  const esc = Panel.esc, icon = Panel.icon;
  const { STATUS } = LB.sync;
  const ACTION = {
    upload: ['upload', 'Отправить на GitHub'], download: ['download', 'Скачать с GitHub'],
    'remove-local': ['trash', 'Удалить локально'], 'remove-remote': ['close', 'Удалить на GitHub'],
  };
  // What became of a file, as the log of a sync says it.
  const DONE = { upload: 'отправлен на GitHub', download: 'скачан с GitHub', 'remove-local': 'удалён локально', 'remove-remote': 'удалён на GitHub' };
  const plural = (count, one, few, many) => `${count} ${count % 10 === 1 && count % 100 !== 11 ? one : [2, 3, 4].includes(count % 10) && ![12, 13, 14].includes(count % 100) ? few : many}`;
  const target = () => ({ repo: state.settings.sync.repo, branch: state.settings.sync.branch });
  const stamp = () => { const now = new Date(), pad = value => String(value).padStart(2, '0'); return `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())} ${pad(now.getHours())}-${pad(now.getMinutes())}`; };

  // ---- what the page knows before anything is compared ------------------------------------------------
  function status() {
    const sync = state.settings.sync;
    if (LB.sync.targetProblems(sync).length || !state.token) return 'setup';
    if (state.syncPlan && state.syncPlan.status === 'conflict') return 'conflict';
    if (state.syncDirty) return state.sync.lastSync ? 'changed' : 'local';
    if (state.syncPlan) return state.syncPlan.status;
    return state.sync.lastSync ? 'synced' : 'local';
  }
  const toneOf = key => ({ setup: '', local: 'warn', changed: 'warn', synced: 'ok', conflict: 'bad' }[key] || '');
  const gitHub = (operation, fields) => Panel.api('github/' + operation, { ...target(), ...fields });

  // Compare the library, GitHub and the state both were in after the last sync.
  async function readPlan() {
    // The log belongs to the sync that was carried out; a new comparison starts clean.
    state.syncLog = null;
    state.syncFailure = null;
    const remote = (await gitHub('tree')).files, local = {};
    for (const dir of ['templates', 'rights', 'state']) {
      for (const entry of (await Panel.api('library/list', { dir })).entries) {
        if (!entry.directory && LB.sync.inScope(entry.path)) local[entry.path] = await LB.sync.blobSha(await Panel.read(entry.path));
      }
    }
    state.syncPlan = { ...LB.sync.plan({ base: state.sync.base, local, remote, everSynced: !!state.sync.lastSync }), local, remote };
    state.syncChoices = {};
    state.syncDirty = false;
    return state.syncPlan;
  }
  // The plan with the choices made for the conflicts; a conflict without a choice stays one.
  const resolved = () => state.syncPlan ? state.syncChoices && Object.keys(state.syncChoices).length ? LB.sync.resolve(state.syncPlan, state.syncChoices) : state.syncPlan : null;

  // ---- what a difference looks like -------------------------------------------------------------------------
  // Line by line: what goes, what comes, what stays.
  function lines(before, after) {
    const n = before.length, m = after.length, table = Array.from({ length: n + 1 }, () => new Uint32Array(m + 1));
    for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) table[i][j] = before[i] === after[j] ? table[i + 1][j + 1] + 1 : Math.max(table[i + 1][j], table[i][j + 1]);
    const out = [];
    let i = 0, j = 0;
    while (i < n && j < m) {
      if (before[i] === after[j]) { out.push({ kind: 'same', text: before[i] }); i++; j++; }
      else if (table[i + 1][j] >= table[i][j + 1]) out.push({ kind: 'out', text: before[i++] });
      else out.push({ kind: 'in', text: after[j++] });
    }
    while (i < n) out.push({ kind: 'out', text: before[i++] });
    while (j < m) out.push({ kind: 'in', text: after[j++] });
    return out;
  }
  const readable = async (bytes, path) => {
    if (!bytes) return ['(' + t('файла нет)')];
    return /\.docx$/i.test(path) ? LB.docx.paragraphsText((await LB.docx.open(bytes)).doc) : Panel.toText(bytes).split('\n');
  };
  async function compare(path) {
    const [local, remote] = [await Panel.read(path).catch(error => error.code === 'missing' ? null : Promise.reject(error)), Panel.decode((await gitHub('download', { path })).content)];
    state.diffs = state.diffs || {};
    state.diffs[path] = lines(await readable(local, path), await readable(remote, path));
  }

  // ---- carrying the plan out -----------------------------------------------------------------------------------
  async function carry(plan) {
    const applied = [], log = [];
    let failure = null;
    const remember = change => { applied.push(change); log.push({ path: change.path, message: DONE[change.action], ok: true }); };
    try {
      // A copy of the library goes first, so that nothing of it can be lost.
      const backup = await Panel.api('library/backup', {}).catch(error => { if (error.code === 'empty') return null; throw error; });
      for (const change of plan.changes) {
        // The version that gives way to a choice is kept beside the library.
        if (change.chosen) await Panel.write(`state/conflicts/${state.conflictStamp}/${change.path}`, change.chosen === 'local' ? Panel.decode((await gitHub('download', { path: change.path })).content) : await Panel.read(change.path));
        if (change.action === 'upload') await gitHub('upload', { path: change.path, content: Panel.encode(await Panel.read(change.path)), sha: change.base && change.base !== change.local ? change.base : undefined, message: 'License Builder: ' + change.path });
        else if (change.action === 'download') await Panel.write(change.path, Panel.decode((await gitHub('download', { path: change.path })).content));
        else if (change.action === 'remove-local') await Panel.api('library/remove', { path: change.path });
        else await gitHub('remove', { path: change.path, sha: change.remote });
        remember(change);
      }
    } catch (error) {
      failure = error.message;
      log.push({ path: null, message: error.message, ok: false });
    }
    state.sync = { schema: LB.sync.SCHEMA, base: LB.sync.nextBase(state.sync.base, applied), lastSync: applied.length || !failure ? LB.nowISO() : state.sync.lastSync, lastResult: failure ? 'error' : 'ok' };
    await Panel.writeJSON(Panel.SYNC, state.sync);
    await Panel.reloadLibrary();
    await Panel.recheck();
    await readPlan().catch(error => Panel.notify(error.message, 'error'));
    state.syncLog = log;
    state.syncFailure = failure;
    if (failure) { Panel.notify(`${t('Синхронизация остановлена')}: ${failure}${t('. Сделанное перечислено ниже.')}`, 'error'); return; }
    const count = action => applied.filter(change => change.action === action).length;
    const one = n => n % 10 === 1 && n % 100 !== 11;
    const said = [];
    if (count('upload')) said.push(`${t('на GitHub')} ${one(count('upload')) ? t('отправлен') : t('отправлено')} ${plural(count('upload'), t('файл'), t('файла'), t('файлов'))}`);
    if (count('download')) said.push(`${t('с GitHub')} ${one(count('download')) ? t('скачан') : t('скачано')} ${plural(count('download'), t('файл'), t('файла'), t('файлов'))}`);
    if (count('remove-local')) said.push(plural(count('remove-local'), t('файл удалён локально'), t('файла удалены локально'), t('файлов удалено локально')));
    if (count('remove-remote')) said.push(plural(count('remove-remote'), t('файл удалён на GitHub'), t('файла удалены на GitHub'), t('файлов удалено на GitHub')));
    Panel.notify(said.length ? `${t('Синхронизировано')}: ${said.join(', ')}.` : t('Синхронизировано: изменений нет.'), 'success');
  }

  // ---- the page ----------------------------------------------------------------------------------------------------
  function render() {
    const sync = state.settings.sync, plan = state.syncPlan;
    // An address not written yet is not a wrong one: it is judged from the first letter typed.
    const problems = state.syncTouched ? LB.sync.targetProblems(sync) : [], blocked = LB.sync.targetProblems(sync).length > 0;
    const chosen = resolved(), unresolved = chosen && chosen.conflicts.length;
    return `<div class="page-head"><h1>${t('Синхронизация')}</h1>${Panel.hint(t('Библиотека лежит на этом компьютере. При желании её копию можно держать в отдельном репозитории GitHub.'))}</div>
      <section class="section" aria-labelledby="h-state"><div class="section-head"><h2 id="h-state">${t('Состояние')}</h2><span class="chip ${toneOf(status())}" id="sync-chip">${esc(t(STATUS[status()]))}</span></div>
        <p class="help">${t('Синхронизируются шаблоны, блоки прав с их каталогом и настройки. Собранные документы и форма лицензии остаются на этом компьютере.')}${state.sync.lastSync ? ` ${t('Последняя синхронизация')}: ${esc(Panel.when(state.sync.lastSync))}.` : ''}</p></section>
      <section class="section" aria-labelledby="h-repo"><div class="section-head"><h2 id="h-repo">${t('Репозиторий GitHub')}${Panel.hint(t('При конфликте автоматическая синхронизация останавливается и ждёт выбора.'))}</h2></div>
        <div class="field"><label for="sync-repo">${t('Репозиторий')}</label><input id="sync-repo" data-sync="repo" value="${esc(sync.repo)}" placeholder="serebracode/ST-Licenses-Archive" autocomplete="off" spellcheck="false"></div>
        <div class="field"><label for="sync-branch">${t('Ветка данных')}</label><input id="sync-branch" data-sync="branch" value="${esc(sync.branch)}" placeholder="codex/word-library" autocomplete="off" spellcheck="false">
          <p class="help${problems.length ? ' is-error' : ''}" id="sync-problems">${problems.length ? esc(problems.map(t).join(' ')) : t('Нужна отдельная ветка данных: основная ветка и репозиторий с программой не подходят.')}</p></div>
        <div class="field"><label for="sync-token">${t('Токен GitHub')}</label>
          <div class="row"><input id="sync-token" type="password" data-token="1" autocomplete="off" spellcheck="false" placeholder="github_pat_…"><button type="button" class="btn" data-action="token-save"${blocked ? ' disabled' : ''}>${icon('key')}${t('Сохранить в связку ключей')}</button></div>
          <p class="help" id="token-state">${state.token ? t('Токен сохранён в связке ключей macOS; в библиотеке и на странице его нет.') : t('Токена нет: нужен тонкий токен с правом Contents для этого репозитория.')} <button type="button" class="link" data-action="token-drop"${state.token ? '' : ' hidden'}>${t('Удалить токен')}</button></p></div>
        <label class="switch"><input type="checkbox" data-sync-auto="1"${sync.auto ? ' checked' : ''}><span>${t('Синхронизировать автоматически после изменений')}</span></label>

      </section>
      <section class="section" aria-labelledby="h-changes"><div class="section-head"><h2 id="h-changes">${t('Изменения')}</h2><button type="button" class="btn subtle small" data-action="plan"${blocked || !state.token ? ' disabled' : ''}>${icon('refresh')}${t('Проверить изменения')}</button></div>
        ${plan ? `<p class="help">${esc(Panel.syncSummary(chosen))}</p>${listOf(chosen)}` : '<p class="help">' + t('Нажмите «Проверить изменения»: панель сравнит библиотеку с GitHub и покажет, что уйдёт туда и что придёт откуда.') + '</p>'}
      </section>
      <section class="section" aria-labelledby="h-run"><div class="section-head"><h2 id="h-run">${t('Синхронизация')}</h2></div>
        <p class="help">${t('Перед синхронизацией в папке backups библиотеки создаётся ZIP-копия.')}${unresolved ? ' ' + t('Для каждого конфликта выберите, какая версия остаётся.') : ''}</p>
        <button type="button" class="btn primary" data-action="sync"${!plan || !plan.changes.length && !plan.conflicts.length || unresolved || state.syncing ? ' disabled' : ''}>${icon('sync')}${t('Синхронизировать')}</button>
        ${state.syncLog && state.syncLog.length ? `<ul class="issues">${state.syncLog.map(entry => `<li class="issue ${entry.ok ? 'ok' : 'error'}">${icon(entry.ok ? 'check' : 'error')}<span>${entry.path ? esc(entry.path) + ' — ' : ''}${esc(t(entry.message))}</span></li>`).join('')}</ul>` : ''}
        ${state.conflictCopies ? `<p class="help">${t('Версии, уступившие выбору, лежат в state/conflicts')}/${esc(state.conflictCopies)}.</p>` : ''}
      </section>`;
  }

  function listOf(plan) {
    if (!plan.changes.length && !plan.conflicts.length) return '';
    return `<ul class="list">${plan.changes.map(change => `<li class="row"><div class="row-main"><span class="title">${esc(change.path)}</span><span class="meta">${t(ACTION[change.action][1])}</span></div><span class="row-tools">${icon(ACTION[change.action][0])}</span></li>`).join('')}
      ${plan.conflicts.map(change => `<li class="row" data-conflict="${esc(change.path)}"><div class="row-main"><span class="title">${esc(change.path)}</span><span class="meta">${t('Изменён и здесь, и на GitHub')}</span>
          <div class="row"><select data-choice="${esc(change.path)}" aria-label="${t('Что остаётся для')} ${esc(change.path)}"><option value="">${t('Выберите версию')}</option><option value="local"${state.syncChoices[change.path] === 'local' ? ' selected' : ''}>${t('Оставить локальную')}</option><option value="remote"${state.syncChoices[change.path] === 'remote' ? ' selected' : ''}>${t('Взять с GitHub')}</option></select>
          <button type="button" class="btn subtle small" data-action="compare" data-path="${esc(change.path)}" aria-expanded="${state.diffs && state.diffs[change.path] ? 'true' : 'false'}">${t('Сравнить')}</button></div>
          ${state.diffs && state.diffs[change.path] ? `<div class="diff" tabindex="0" aria-label="${t('Различия')} ${esc(change.path)}">${state.diffs[change.path].map(line => `<div class="line ${line.kind}"><span class="mark">${line.kind === 'out' ? '−' : line.kind === 'in' ? '+' : ' '}</span>${esc(line.text) || ' '}</div>`).join('')}</div>` : '<p class="help">' + t('Сравнить: строки с «−» есть только в локальной версии, с «+» — только на GitHub.') + '</p>'}
        </div></li>`).join('')}</ul>`;
  }

  // ---- what the user does ------------------------------------------------------------------------------------------
  function saveTarget() {
    const sync = state.settings.sync;
    Panel.writeJSON(Panel.SETTINGS, state.settings).catch(error => Panel.notify(error.message, 'error'));
    Panel.renderFoot();
  }
  async function tokenState() {
    state.token = LB.sync.targetProblems(state.settings.sync).length ? false : (await Panel.api('token/has', target())).present;
  }

  const actions = {
    'token-save': async () => {
      const input = document.getElementById('sync-token');
      if (!input.value.trim()) throw new LB.LbError('token', t('Вставьте токен GitHub в поле.'));
      const saved = await Panel.api('token/set', { ...target(), token: input.value.trim() });
      input.value = '';
      await tokenState();
      // A record of another build of the helper may have stayed in the keychain; it is not used.
      Panel.notify(saved.stayed ? t('Токен сохранён. Запись прежней сборки помощника осталась в связке ключей и не используется.')
        : t('Токен сохранён в связку ключей. Панель получает от помощника только ответ, есть ли он.'), saved.stayed ? 'warning' : 'success');
    },
    'token-drop': async () => {
      if (!await Panel.confirm({ title: t('Удалить токен из связки ключей?'), text: t('Синхронизация перестанет работать, пока не сохранён новый токен.'), ok: t('Удалить') })) return;
      const removed = await Panel.api('token/delete', target());
      await tokenState();
      if (removed.stayed) Panel.notify(t('Токен больше не используется. Запись прежней сборки помощника осталась в связке ключей — удалить её можно там вручную (Связка ключей → «login», служба com.serebracode.licensebuilder.helper).'), 'warning');
    },
    plan: async () => { await readPlan(); },
    compare: async target => { await compare(target.dataset.path); },
    sync: async () => {
      const plan = resolved();
      if (!plan || plan.conflicts.length) return;
      // A conflict that was decided carries its choice along, so that the other version is kept.
      state.conflictStamp = stamp();
      const marked = plan.changes.map(change => state.syncPlan.conflicts.some(conflict => conflict.path === change.path) ? { ...change, chosen: state.syncChoices[change.path] } : change);
      if (marked.some(change => change.chosen)) state.conflictCopies = state.conflictStamp; else state.conflictCopies = null;
      state.syncing = true;
      Panel.render();
      try { await carry({ ...plan, changes: marked }); }
      finally { state.syncing = false; Panel.render(); }
    },
  };

  function input(target) {
    if (!target.dataset.sync) return;
    state.syncTouched = true;
    state.settings.sync[target.dataset.sync] = target.dataset.sync === 'branch' ? target.value.trim() : target.value.trim().replace(/^https:\/\/github\.com\//i, '').replace(/\/+$/, '').replace(/\.git$/i, '');
    const listed = LB.sync.targetProblems(state.settings.sync);
    const problems = document.getElementById('sync-problems');
    if (problems) { problems.textContent = listed.map(t).join(' ') || t('Нужна отдельная ветка данных: основная ветка и репозиторий с программой не подходят.'); problems.classList.toggle('is-error', !!listed.length); }
    // What may be done with the repository follows its address at once, not at the next drawing.
    const blocked = listed.length > 0;
    document.querySelectorAll('[data-action="token-save"], [data-action="plan"]').forEach(button => { button.disabled = blocked || button.dataset.action === 'plan' && !state.token; });
    saveTarget();
  }
  async function change(target) {
    // The version chosen for a conflict; an empty choice leaves it a conflict.
    if (target.dataset.choice != null) { state.syncChoices[target.dataset.choice] = target.value || undefined; return true; }
    if (target.dataset.syncAuto == null) return false;
    state.settings.sync.auto = target.checked;
    await Panel.writeJSON(Panel.SETTINGS, state.settings);
    if (target.checked) Panel.scheduleAutoSync();
  }

  Panel.scheduleAutoSync = () => {
    clearTimeout(Panel.autoTimer);
    Panel.autoTimer = setTimeout(async () => {
      if (state.syncing) return;
      try {
        const plan = await readPlan();
        if (plan.conflicts.length) { Panel.notify(t('Синхронизация нашла конфликт: версия для каждого файла выбирается на вкладке «Синхронизация».'), 'warning'); return; }
        if (plan.changes.length) { state.conflictStamp = stamp(); await carry(plan); Panel.render(); }
      } catch (error) { Panel.notify(t('Автоматическая синхронизация не удалась') + ': ' + error.message, 'error'); }
    }, 4000);
  };

  Panel.views.sync = {
    tab: 'sync', nav: 'Синхронизация', title: 'Синхронизация', render, actions, input, change,
    status: () => ({ key: status(), label: t(STATUS[status()]) }),
    snapshot: () => ({ status: status(), target: { ...state.settings.sync }, token: !!state.token,
      plan: state.syncPlan && { status: state.syncPlan.status, summary: LB.sync.summary(state.syncPlan), changes: state.syncPlan.changes.map(change => change.action + ' ' + change.path), conflicts: state.syncPlan.conflicts.map(change => change.path) },
      log: state.syncLog, lastSync: state.sync.lastSync }),
  };
  Panel.tokenState = tokenState;
})(typeof globalThis !== 'undefined' ? globalThis : this);
