// The support page: what is running on this computer, and what to do when the pane does not open.
(function () {
  'use strict';
  const $ = id => document.getElementById(id);
  const esc = value => String(value == null ? '' : value);
  const notice = (message, kind) => { $('notice').hidden = !message; $('notice').className = 'notice ' + kind; $('notice').textContent = message; };
  const day = value => { const date = new Date(value); return isNaN(date) ? '—' : date.toLocaleDateString('ru-RU'); };
  async function api(path, body) {
    const response = await fetch('/api/' + path, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body || {}) });
    const reply = await response.json();
    if (!response.ok || reply.ok === false) throw new Error(reply.error || 'Помощник не ответил.');
    return reply;
  }
  const facts = [
    ['Помощник', s => 'работает, версия ' + s.version],
    ['Библиотека', s => s.library],
    ['Шаблоны в библиотеке', s => s.templates.length ? s.templates.join(', ') : 'нет'],
    ['Блоков прав', s => String(s.rights)],
    ['Microsoft Word', s => s.word.installed ? 'установлен, версия ' + (s.word.version || 'неизвестна') : 'не найден'],
    ['Надстройка для Word', s => s.manifest.installed ? (s.manifest.current ? 'установлена и актуальна' : 'установлена, но устарела: нажмите «Подключить Word»') : 'не установлена: нажмите «Подключить Word» в помощнике'],
    ['Сертификат localhost', s => 'действует до ' + day(s.certificate.expires) + (s.certificate.trusted ? ', macOS доверяет' : ', macOS пока не доверяет')],
  ];
  async function show() {
    try {
      const status = await api('status');
      $('connection').textContent = 'Помощник работает'; $('connection').className = 'state on';
      $('facts').innerHTML = facts.map(([name, value]) => `<div><dt>${name}</dt><dd>${value(status)}</dd></div>`).join('');
    } catch (error) {
      $('connection').textContent = 'Помощник не отвечает';
      notice('Помощник License Builder не отвечает: ' + error.message + ' Запустите его из папки «Программы» и обновите страницу.', 'error');
      $('facts').innerHTML = '';
    }
  }
  $('reveal').addEventListener('click', () => api('library/open', { dir: '', reveal: true }).catch(error => notice(error.message, 'error')));
  $('backup').addEventListener('click', () => api('library/backup', {}).then(reply => notice('Резервная копия: ' + reply.path, 'success')).catch(error => notice(error.message, 'error')));
  show();
})();
