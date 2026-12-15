// License Builder — the document the user has open in Word, as the pane reads and changes it.
// Every change goes through Word itself, so it is at once in the document and can be undone there.
(function (root) {
  'use strict';
  const LB = root.LB;
  const NS = LB.docx.LB_NS;

  const reason = error => {
    if (error instanceof LB.LbError) return error;
    // What Word answers when it refuses an action.
    const message = String(error && (error.message || error.debugInfo && error.debugInfo.message) || error);
    return new LB.LbError('word', 'Word не выполнил действие: ' + message.replace(/^Generic\s*::\s*/i, '').slice(0, 200));
  };
  const through = work => work().catch(error => { throw reason(error); });
  const clean = value => LB.cleanText(String(value == null ? '' : value));

  // What the pane may do to the open document at all.
  async function ready() {
    return new Promise(resolve => { root.Office.onReady(resolve); });
  }
  async function available() {
    if (!root.Office) return false;
    // Word's API may not be available until Office has finished initializing.
    // Outside Word the library of Office may never answer; the pane does not wait for it.
    const answer = ready().then(info => !!info && info.host === root.Office.HostType.Word && !!root.Word && typeof root.Word.run === 'function').catch(() => false);
    return Promise.race([answer, new Promise(resolve => setTimeout(() => resolve(false), 4000))]);
  }
  const info = () => ({
    url: clean(root.Office.context.document.url), mode: root.Office.context.document.mode || '',
    name: clean(root.Office.context.document.url).split('/').pop() || 'Документ', platform: root.Office.context.platform || '',
  });
  const writable = () => {
    if (info().mode === root.Office.DocumentMode.ReadOnly) throw new LB.LbError('readonly', 'Документ открыт только для чтения. Снимите защиту или откройте его для редактирования.');
  };

  // ---- fields ---------------------------------------------------------------------------------------
  async function selection() {
    return through(() => root.Word.run(async context => {
      const range = context.document.getSelection();
      range.load('text');
      await context.sync();
      return { text: clean(range.text) };
    }));
  }

  async function controls() {
    return through(() => root.Word.run(async context => {
      const all = context.document.contentControls;
      all.load('id, tag, title, text');
      await context.sync();
      return all.items.map(control => ({ id: String(control.id), tag: control.tag || '', title: control.title || '', text: clean(control.text).slice(0, 200) }));
    }));
  }

  // The selection becomes a control carrying the tag and the name.
  async function wrap(tag, title) {
    writable();
    return through(() => root.Word.run(async context => {
      const range = context.document.getSelection();
      range.load('text');
      await context.sync();
      const text = clean(range.text);
      if (!text.trim()) throw new LB.LbError('selection', 'Ничего не выделено. Выделите текст в документе и повторите.');
      const control = range.insertContentControl();
      control.tag = tag;
      control.title = title;
      control.load('id');
      await context.sync();
      return { id: String(control.id), text };
    }));
  }

  async function rename(tag, title) {
    writable();
    return through(() => root.Word.run(async context => {
      const mine = context.document.contentControls.getByTag(tag);
      mine.load('id');
      await context.sync();
      const items = mine.items;
      for (const control of items) control.title = title;
      await context.sync();
      return items.length;
    }));
  }

  // The controls carrying the tag give up the control and keep their text. What Word makes of
  // "keep the text" is verified on the first of them, so that a Word reading it the other way
  // round loses no text.
  async function remove(tag) {
    writable();
    return through(() => root.Word.run(async context => {
      const mine = context.document.contentControls.getByTag(tag);
      mine.load('id, text');
      await context.sync();
      const items = mine.items, kept = [];
      let keeps = true;
      for (const control of items) {
        const text = clean(control.text), range = control.getRange();
        range.load('text');
        await context.sync();
        const before = clean(range.text);
        control.delete(keeps);
        await context.sync();
        let after;
        try { range.load('text'); await context.sync(); after = clean(range.text); } catch (error) { after = before; }
        if (text && text !== after) {
          if (keeps) {
            // This Word reads the flag the other way round: the text goes back where it was.
            range.insertText(before);
            await context.sync();
            keeps = false;
          } else throw new LB.LbError('word', 'Не удалось снять метку, сохранив текст. Отмените действие в Word (⌘Z).');
        }
        kept.push(text);
      }
      return { removed: items.length, kept };
    }));
  }

  // Shows the control in the document: selects its range, as the retained probe did.
  async function select(id) {
    return through(() => root.Word.run(async context => {
      context.document.contentControls.getById(Number(id)).getRange().select();
      await context.sync();
    }));
  }

  // ---- the metadata of the document --------------------------------------------------------------------
  const part = async context => {
    const parts = context.document.customXmlParts.getByNamespace(NS);
    parts.load('id');
    await context.sync();
    return parts;
  };

  async function metadata() {
    return through(() => root.Word.run(async context => {
      const parts = await part(context);
      if (!parts.items.length) return null;
      const xml = parts.items[0].getXml();
      await context.sync();
      const document = new DOMParser().parseFromString(xml.value, 'application/xml');
      let data;
      try { data = JSON.parse(document.documentElement.textContent); } catch (error) { throw new LB.LbError('metadata', 'Служебные данные шаблона повреждены.'); }
      if (!data || typeof data !== 'object') throw new LB.LbError('metadata', 'Служебные данные шаблона повреждены.');
      return data;
    }));
  }

  async function setMetadata(data) {
    writable();
    const body = JSON.stringify(data, null, 1).replace(/&/g, '&amp;').replace(/</g, '&lt;');
    const xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<lb xmlns="${NS}">${body}</lb>`;
    return through(() => root.Word.run(async context => {
      const parts = await part(context);
      if (parts.items.length) parts.items[0].setXml(xml); else context.document.customXmlParts.add(xml);
      await context.sync();
    }));
  }

  // ---- the document as a file -----------------------------------------------------------------------------
  // The document in its DOCX form, as it is now.
  function bytes() {
    return new Promise((resolve, reject) => {
      root.Office.context.document.getFileAsync(root.Office.FileType.Compressed, { sliceSize: 4194304 }, result => {
        if (result.status !== 'succeeded') return reject(new LB.LbError('file', 'Word не отдал документ как файл.'));
        const file = result.value, chunks = [];
        const failed = failure => { file.closeAsync(() => reject(new LB.LbError('file', 'Word не отдал документ как файл: ' + failure))); };
        const next = index => {
          if (index >= file.sliceCount) return file.closeAsync(() => resolve(join(chunks)));
          file.getSliceAsync(index, slice => {
            if (slice.status !== 'succeeded' || !slice.value) return failed('часть документа не прочитана.');
            chunks.push(slice.value.data);
            next(index + 1);
          });
        };
        next(0);
      });
    });
  }
  function join(chunks) {
    const parts = chunks.map(chunk => typeof chunk === 'string' ? Uint8Array.from(chunk, char => char.charCodeAt(0) & 0xff) : new Uint8Array(chunk));
    const out = new Uint8Array(parts.reduce((size, item) => size + item.length, 0));
    let at = 0;
    for (const item of parts) { out.set(item, at); at += item.length; }
    return out;
  }

  // The document as a file that agrees with what is open: Word hands out the file as it was
  // saved, so a change not saved yet would be missing from it.
  async function file() {
    const [data, live] = await Promise.all([bytes(), controls()]);
    const pkg = await LB.docx.open(data);
    const saved = LB.docx.controls(pkg.doc).length;
    if (saved !== live.length) throw new LB.LbError('unsaved', 'В файле документа нет последних изменений. Сохраните документ в Word и повторите.');
    return data;
  }

  Object.assign(LB, { word: { ready, available, info, selection, controls, wrap, rename, remove, select, metadata, setMetadata, bytes, file } });
})(typeof globalThis !== 'undefined' ? globalThis : this);
