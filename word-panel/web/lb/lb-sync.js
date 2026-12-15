// License Builder — GitHub sync as a three-way comparison: the local library, GitHub, and the
// state both were in after the last sync. A file changed on one side moves to the other; a file
// changed on both is a conflict and waits for the user to choose.
(function (root) {
  'use strict';
  const LB = root.LB;
  const SCHEMA = 'licensebuilder/sync/1';
  const STATUS = Object.freeze({ setup: 'Не настроено', local: 'Локально', changed: 'Есть изменения', synced: 'Синхронизировано', conflict: 'Конфликт', error: 'Ошибка', busy: 'Выполняется…' });
  // Documents never go to the repository that holds the program, nor to the branch that holds the release.
  const FORBIDDEN_REPOS = ['licensebuilder'];
  const FORBIDDEN_BRANCHES = ['main', 'master'];
  // What makes up the library: templates, rights blocks with their catalogue, and the settings.
  // Built documents and form data stay on this computer.
  const inScope = path => /^(templates\/[^\u0000-\u001f\u007f/\\:*?"<>|]+\.docx|rights\/[^\u0000-\u001f\u007f/\\:*?"<>|]+\.docx|rights\/catalogue\.json|state\/settings\.json)$/.test(path);

  // What GitHub calls a file: the SHA-1 of a git blob.
  async function blobSha(bytes) {
    const data = bytes instanceof Uint8Array ? bytes : LB.zip.encodeText(String(bytes == null ? '' : bytes));
    const head = LB.zip.encodeText(`blob ${data.length}\u0000`);
    const all = new Uint8Array(head.length + data.length);
    all.set(head, 0);
    all.set(data, head.length);
    return [...new Uint8Array(await root.crypto.subtle.digest('SHA-1', all))].map(byte => byte.toString(16).padStart(2, '0')).join('');
  }

  // The user's choice of repository and branch, or the reasons it cannot be used.
  function targetProblems(target) {
    const { repo, branch } = normalizeTarget(target);
    const problems = [];
    if (!/^[A-Za-z0-9][A-Za-z0-9-]*\/[A-Za-z0-9_.-]+$/.test(repo)) problems.push('Укажите репозиторий в виде владелец/имя.');
    else if (FORBIDDEN_REPOS.includes(repo.split('/')[1].toLowerCase())) problems.push('Репозиторий с программой нельзя использовать для документов.');
    if (!branch) problems.push('Укажите отдельную ветку данных.');
    else if (FORBIDDEN_BRANCHES.includes(branch.toLowerCase())) problems.push('Основная ветка запрещена: укажите отдельную ветку данных.');
    else if (!/^[A-Za-z0-9][A-Za-z0-9._\/-]*$/.test(branch)) problems.push('Имя ветки содержит недопустимые символы.');
    return problems;
  }

  function normalizeTarget(target) {
    const repo = String(target && target.repo || '').trim().replace(/\/+$/, '').replace(/^https:\/\/github\.com\//, '').replace(/\.git$/, '').replace(/\/+$/, '');
    return { repo, branch: String(target && target.branch || '').trim() };
  }

  function normalizeState(state) {
    if (!state || typeof state !== 'object') return { schema: SCHEMA, base: {}, lastSync: null, lastResult: null };
    const base = {};
    if (state.base && typeof state.base === 'object') for (const [path, sha] of Object.entries(state.base)) if (inScope(path) && /^[0-9a-f]{40}$/.test(sha)) base[path] = sha;
    return { schema: SCHEMA, base, lastSync: typeof state.lastSync === 'string' ? state.lastSync : null, lastResult: typeof state.lastResult === 'string' ? state.lastResult : null };
  }

  // Compare the three sides. Each side maps a path to its blob SHA; a missing file has no entry.
  function plan(sides) {
    const [base, local, remote] = ['base', 'local', 'remote'].map(name => sides[name] || {});
    const paths = [...new Set([...Object.keys(base), ...Object.keys(local), ...Object.keys(remote)])].filter(inScope).sort();
    const changes = [], conflicts = [];
    for (const path of paths) {
      if (local[path] === remote[path]) continue;  // the same on both sides, or on neither
      if (local[path] === base[path]) changes.push({ path, action: remote[path] ? 'download' : 'remove-local', base: base[path], local: local[path], remote: remote[path] });
      else if (remote[path] === base[path]) changes.push({ path, action: local[path] ? 'upload' : 'remove-remote', base: base[path], local: local[path], remote: remote[path] });
      else conflicts.push({ path, base: base[path], local: local[path], remote: remote[path] });
    }
    return { changes, conflicts, status: statusOf(changes, conflicts, !!sides.everSynced) };
  }

  function statusOf(changes, conflicts, everSynced) {
    if (conflicts.length) return 'conflict';
    if (changes.length) return everSynced || changes.some(change => change.action !== 'upload') ? 'changed' : 'local';
    return 'synced';
  }

  // The user's answer to a conflict: one side wins for that file, the other version is kept as a copy.
  function resolve(plan, choices) {
    const conflicts = [], changes = plan.changes.slice();
    for (const conflict of plan.conflicts) {
      const choice = choices[conflict.path];
      if (choice === 'local') changes.push({ ...conflict, action: conflict.local ? 'upload' : 'remove-remote', base: conflict.remote });
      else if (choice === 'remote') changes.push({ ...conflict, action: conflict.remote ? 'download' : 'remove-local', base: conflict.local });
      else conflicts.push(conflict);
    }
    return { changes, conflicts, status: statusOf(changes, conflicts, true) };
  }

  // What the sides will be once the plan has run: the base of the next comparison.
  function nextBase(current, applied) {
    const base = {};
    for (const [path, sha] of Object.entries(current || {})) if (inScope(path)) base[path] = sha;
    for (const change of applied) {
      const sha = change.action === 'upload' ? change.local : change.remote;
      if (sha) base[change.path] = sha; else delete base[change.path];
    }
    return base;
  }

  function summary(plan) {
    const count = action => plan.changes.filter(change => change.action === action).length;
    const parts = [];
    if (count('upload')) parts.push(`отправить: ${count('upload')}`);
    if (count('download')) parts.push(`скачать: ${count('download')}`);
    if (count('remove-remote')) parts.push(`удалить на GitHub: ${count('remove-remote')}`);
    if (count('remove-local')) parts.push(`удалить локально: ${count('remove-local')}`);
    if (plan.conflicts.length) parts.push(`конфликтов: ${plan.conflicts.length}`);
    // A sentence, as the pane shows it.
    const text = parts.join(', ') || 'изменений нет';
    return text[0].toUpperCase() + text.slice(1);
  }

  Object.assign(LB, { sync: { SCHEMA, STATUS, inScope, blobSha, targetProblems, normalizeTarget, normalizeState, plan, resolve, nextBase, summary } });
})(typeof globalThis !== 'undefined' ? globalThis : this);
