// License Builder — the rights base: the article 3 blocks the user keeps, in a catalogue.
// Every operation returns a new catalogue; none of them changes the one it was given.
(function (root) {
  'use strict';
  const LB = root.LB;
  const SCHEMA = 'licensebuilder/rights/1';
  const STEP = 10;
  const ID = /^[a-z0-9][a-z0-9-]{0,79}$/;

  const fail = message => { throw new LB.LbError('catalogue', message); };
  const now = () => LB.nowISO();
  const clean = value => String(value == null ? '' : value).trim();

  // A catalogue as the program reads it, or a reason why it cannot.
  function normalize(catalogue) {
    if (!catalogue || typeof catalogue !== 'object' || catalogue.schema !== SCHEMA || !Array.isArray(catalogue.types)) fail('Каталог базы прав повреждён: ожидается список типов.');
    const ids = new Set(), files = new Set(), types = [];
    for (const item of catalogue.types) {
      if (!item || typeof item !== 'object' || !ID.test(item.id || '')) fail('В каталоге базы прав есть запись без кода или с неверным кодом.');
      if (!clean(item.title)) fail(`Запись «${item.id}» в базе прав не имеет названия.`);
      if (ids.has(item.id)) fail(`Код «${item.id}» встречается в базе прав дважды.`);
      const file = clean(item.file) || `${item.id}.docx`;
      if (!/^[^\u0000-\u001f\u007f/\\:*?"<>|]+\.docx$/.test(file) || files.has(file)) fail(`Файл блока «${file}» назван неверно или используется дважды.`);
      ids.add(item.id);
      files.add(file);
      types.push({ id: item.id, title: clean(item.title), description: clean(item.description), file, order: Number(item.order) || 0, archived: !!item.archived,
        list: item.list === 'article' ? 'article' : 'keep', source: item.source && typeof item.source === 'object' ? item.source : null,
        version: Number(item.version) || 1, createdAt: item.createdAt || now(), updatedAt: item.updatedAt || now() });
    }
    return { schema: SCHEMA, updatedAt: catalogue.updatedAt || now(), types: renumber(sort(types)) };
  }

  const sort = types => types.slice().sort((a, b) => a.order - b.order || a.title.localeCompare(b.title, 'ru'));
  const renumber = types => types.map((item, index) => ({ ...item, order: (index + 1) * STEP }));
  const blank = () => ({ schema: SCHEMA, updatedAt: now(), types: [] });

  function find(catalogue, id) {
    const item = catalogue.types.find(candidate => candidate.id === id);
    if (!item) fail(`В базе прав нет типа «${id}».`);
    return item;
  }

  function write(catalogue, types) { return { ...catalogue, updatedAt: now(), types: renumber(sort(types)) }; }

  function change(catalogue, id, patch) {
    return write(catalogue, catalogue.types.map(item => item.id === id ? { ...item, ...patch, version: item.version + 1, updatedAt: now() } : item));
  }

  // A code nobody uses yet, made from the title.
  function uniqueId(catalogue, title) {
    const base = LB.slug(title) || 'type';
    let id = base;
    for (let n = 2; catalogue.types.some(item => item.id === id); n++) id = `${base}-${n}`;
    return id;
  }

  // A new block: it goes to the end of the active list.
  function add(catalogue, entry) {
    const title = clean(entry.title);
    if (!title) fail('Укажите название типа права.');
    const id = entry.id && ID.test(entry.id) && !catalogue.types.some(item => item.id === entry.id) ? entry.id : uniqueId(catalogue, title);
    const item = { id, title, description: clean(entry.description), file: entry.file || `${id}.docx`, order: Math.max(0, ...catalogue.types.map(other => other.order)) + STEP, archived: false,
      list: entry.list === 'article' ? 'article' : 'keep', source: entry.source || null, version: 1, createdAt: now(), updatedAt: now() };
    if (catalogue.types.some(other => other.file === item.file)) fail(`Файл «${item.file}» уже есть в базе прав.`);
    const written = write(catalogue, catalogue.types.concat(item));
    return { catalogue: written, item: written.types.find(candidate => candidate.id === id) };
  }

  function rename(catalogue, id, title) {
    find(catalogue, id);
    if (!clean(title)) fail('Название типа права не может быть пустым.');
    return change(catalogue, id, { title: clean(title) });
  }

  function describe(catalogue, id, description) { return change(catalogue, find(catalogue, id).id, { description: clean(description) }); }

  // Archiving is the only way a block leaves the list: a deleted file would return from GitHub.
  function archive(catalogue, id, archived) { return change(catalogue, find(catalogue, id).id, { archived: !!archived }); }

  function setList(catalogue, id, list) { return change(catalogue, find(catalogue, id).id, { list: list === 'article' ? 'article' : 'keep' }); }

  // Move a block in front of another one; without the other, to the end.
  function move(catalogue, id, beforeId) {
    const item = find(catalogue, id);
    const rest = sort(catalogue.types).filter(candidate => candidate.id !== id);
    const at = beforeId ? rest.findIndex(candidate => candidate.id === beforeId) : -1;
    rest.splice(at < 0 ? rest.length : at, 0, item);
    return write(catalogue, renumber(rest));
  }

  const active = catalogue => sort(catalogue.types).filter(item => !item.archived);

  // What a selection in the form points at.
  function selection(catalogue, ids) {
    const blocks = [], missing = [], archived = [], seen = new Set(), duplicates = [];
    for (const id of ids || []) {
      const item = catalogue.types.find(candidate => candidate.id === id);
      if (!item) { missing.push(id); continue; }
      if (seen.has(id)) { duplicates.push(item); continue; }
      seen.add(id);
      if (item.archived) archived.push(item);
      blocks.push(item);
    }
    return { blocks, missing, archived, duplicates };
  }

  // The notes stored inside a block file.
  function blockMetadata(item) {
    return { schema: 'licensebuilder/metadata/1', kind: 'rights-block', title: item.title, source: item.source || null };
  }

  Object.assign(LB, { rights: { SCHEMA, STEP, normalize, blank, find, active, selection, add, rename, describe, archive, setList, move, uniqueId, blockMetadata } });
})(typeof globalThis !== 'undefined' ? globalThis : this);
