// License Builder — the «База прав» view: the blocks article 3 is made of.
(function (root) {
  'use strict';
  const t = root.LBPanel.t;
  const LB = root.LB, Panel = root.LBPanel, state = Panel.state;
  const esc = Panel.esc, icon = Panel.icon;
  const itemOf = target => LB.rights.find(state.catalogue, target.dataset.id);
  const questions = (title = '', description = '') => [
    { name: 'title', label: t('Название типа права'), value: title, required: true, placeholder: t('Например: Базовая (offline)') },
    { name: 'description', label: t('Описание'), type: 'textarea', value: description, placeholder: t('Необязательно: чем этот блок отличается от остальных') },
  ];

  // Every change to the catalogue writes it as a whole.
  async function change(work, message) {
    state.catalogue = work(state.catalogue);
    await Panel.writeJSON(Panel.CATALOGUE, state.catalogue);
    if (message) Panel.notify(message, 'success');
    Panel.libraryChanged();
  }

  function row(item, archived) {
    const siblings = (archived ? state.catalogue.types : LB.rights.active(state.catalogue)).filter(other => other.archived === archived).sort((a, b) => a.order - b.order);
    const index = siblings.findIndex(other => other.id === item.id);
    const marked = state.form.rights.includes(item.id);
    return `<li class="row">
      <div class="row-main">
        <span class="title">${esc(item.title)}${marked ? ' <span class="tag">' + t('в лицензии') + '</span>' : ''}</span>
        ${item.description ? `<span class="desc">${esc(item.description)}</span>` : ''}
        <span class="meta">${t('версия')} ${item.version} · ${t('изменён')} ${Panel.day(item.updatedAt)}${item.source && item.source.file ? ` · ${t('источник')}: ${esc(item.source.file)}` : ''}</span>
      </div>
      <div class="row-tools">
        ${archived ? '' : `<button type="button" class="btn icon" data-action="up" data-id="${esc(item.id)}" aria-label="${t('Выше')}" title="${t('Выше')}"${index === 0 ? ' disabled' : ''}>${icon('up')}</button>
        <button type="button" class="btn icon" data-action="down" data-id="${esc(item.id)}" aria-label="${t('Ниже')}" title="${t('Ниже')}"${index === siblings.length - 1 ? ' disabled' : ''}>${icon('down')}</button>`}
        <details class="more inline" data-open="right-${esc(item.id)}" data-text="${esc(item.file)}"><summary>${t('Текст')}</summary><div class="blocktext"></div></details>
        ${archived ? `<button type="button" class="btn subtle small" data-action="restore" data-id="${esc(item.id)}">${icon('restore')}${t('Вернуть')}</button>` : `<button type="button" class="btn icon" data-action="edit" data-id="${esc(item.id)}" aria-label="${t('Название и описание')}" title="${t('Название и описание')}">${icon('pencil')}</button>
        <button type="button" class="btn icon" data-action="open" data-id="${esc(item.id)}" aria-label="${t('Открыть блок в Word')}" title="${t('Открыть блок в Word')}">${icon('word')}</button>
        <button type="button" class="btn icon" data-action="archive" data-id="${esc(item.id)}" aria-label="${t('В архив')}" title="${t('В архив')}">${icon('archive')}</button>`}
      </div>
    </li>`;
  }

  function render() {
    const active = LB.rights.active(state.catalogue), archived = state.catalogue.types.filter(item => item.archived).sort((a, b) => a.order - b.order);
    return `<div class="page-head"><h1>${t('База прав')}</h1>${Panel.hint(t('Блоки, из которых собирается статья 3 договора. Порядок здесь — порядок отметок в лицензии.'))}</div>
      <div class="toolbar">
        <button type="button" class="btn" data-action="add">${icon('plus')}${t('Добавить DOCX')}</button>
        ${state.inWord ? `<button type="button" class="btn" data-action="cut">${icon('scissor')}${t('Из выделенного в Word')}</button>` : ''}
      </div>
      ${active.length ? `<ul class="list">${active.map(item => row(item, false)).join('')}</ul>` : '<p class="help">' + t('База прав пуста. Добавьте DOCX со статьёй 3 целиком или возьмите её из открытого документа.') + '</p>'}
      ${archived.length ? `<details class="more"><summary>${t('Архив')} (${archived.length})</summary><ul class="list">${archived.map(item => row(item, true)).join('')}</ul><p class="help">${t('Архивный блок не отмечается в лицензии, но остаётся в базе: удалённый файл вернулся бы с GitHub.')}</p></details>` : ''}`;
  }

  async function store(bytes, answers, source) {
    // The document is a block once it says so; what is not a document is refused here.
    const made = await LB.edit.block(bytes, { title: answers.title, source });
    if (made.empty) throw new LB.LbError('empty-block', t('В документе нет текста.'));
    const { catalogue, item } = LB.rights.add(state.catalogue, { title: answers.title, description: answers.description, source: made.source || source || null, list: 'keep' });
    state.catalogue = catalogue;
    await Panel.write('rights/' + item.file, made.bytes);
    await Panel.writeJSON(Panel.CATALOGUE, state.catalogue);
    Panel.dropBlock(item.file);
    Panel.libraryChanged();
    Panel.notify(`${t('Блок')} «${item.title}» ${t('добавлен в базу прав.')}`, 'success');
  }

  const actions = {
    add: async () => {
      const picked = await Panel.api('pick', {});
      const bytes = Panel.decode(picked.content || '');
      const name = picked.name.replace(/\.docx$/i, '').replace(/[_]+/g, ' ').trim();
      const answers = await Panel.form({ title: t('Новый блок прав'), text: `${t('Файл')}: ${picked.name}`, fields: questions(name), ok: t('Добавить') });
      if (answers) await store(bytes, answers, { file: picked.name, importedAt: LB.nowISO() });
    },
    cut: async () => {
      const info = LB.word.info();
      const answers = await Panel.form({ title: t('Блок из выделенного'), text: `${t('Выделенное в документе')} «${info.name}» ${t('станет отдельным блоком прав. Сам документ не изменится.')}`, fields: questions(), ok: t('Вырезать блок') });
      if (!answers) return;
      await LB.word.wrap(LB.edit.CUT, t('Фрагмент'));
      try {
        const made = await LB.edit.cutBlock(await LB.word.file(), { title: answers.title, source: { file: info.name, importedAt: LB.nowISO() } });
        if (made.empty) throw new LB.LbError('empty-block', t('Выделенный фрагмент пуст.'));
        const { catalogue, item } = LB.rights.add(state.catalogue, { title: answers.title, description: answers.description, source: made.source, list: 'keep' });
        state.catalogue = catalogue;
        await Panel.write('rights/' + item.file, made.bytes);
        await Panel.writeJSON(Panel.CATALOGUE, state.catalogue);
        Panel.dropBlock(item.file);
        Panel.libraryChanged();
        Panel.notify(`${t('Блок')} «${item.title}» ${t('добавлен в базу прав.')}`, 'success');
      } finally {
        // The marker has done its work: the selection is as it was.
        await LB.word.remove(LB.edit.CUT).catch(() => {});
      }
    },
    edit: async target => {
      const item = itemOf(target);
      const answers = await Panel.form({ title: t('Название и описание'), fields: questions(item.title, item.description) });
      if (answers) await change(catalogue => LB.rights.describe(LB.rights.rename(catalogue, item.id, answers.title), item.id, answers.description));
    },
    archive: async target => {
      const item = itemOf(target);
      if (!await Panel.confirm({ title: `${t('Архивировать')} «${item.title}»?`, text: t('Блок останется в архиве базы прав; вернуть его можно в любой момент.'), ok: t('В архив') })) return;
      if (state.form.rights.includes(item.id)) { state.form.rights = state.form.rights.filter(id => id !== item.id); Panel.saveForm(); await Panel.recheck(); }
      await change(catalogue => LB.rights.archive(catalogue, item.id, true), `${t('Блок')} «${item.title}» ${t('в архиве.')}`);
    },
    restore: async target => {
      const item = itemOf(target);
      await change(catalogue => LB.rights.archive(catalogue, item.id, false), `${t('Блок')} «${item.title}» ${t('возвращён из архива.')}`);
    },
    open: target => Panel.api('library/open', { path: 'rights/' + itemOf(target).file }),
    up: target => step(target, -1),
    down: target => step(target, 1),
  };

  // A block moves in front of the one above it, or behind the one below.
  async function step(target, way) {
    const item = itemOf(target), list = LB.rights.active(state.catalogue), at = list.findIndex(other => other.id === item.id);
    const before = way < 0 ? list[at - 1] : list[at + 2];
    await change(catalogue => LB.rights.move(catalogue, item.id, before ? before.id : null));
  }

  Panel.views.rights = {
    tab: 'rights', nav: 'Права', title: 'База прав', render, actions,
    snapshot: () => ({
      active: LB.rights.active(state.catalogue).map(item => item.title),
      archived: state.catalogue.types.filter(item => item.archived).map(item => item.title),
    }),
  };
})(typeof globalThis !== 'undefined' ? globalThis : this);
