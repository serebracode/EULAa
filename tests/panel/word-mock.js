// A stand-in for Word's JavaScript API, for the tests of the pane outside Word.
// The "open document" is a real DOCX package in memory: what the pane does to the document
// changes that package, and getFileAsync hands it back as a file. Only what the pane uses is
// imitated; values are there at once, where Word makes every call wait for context.sync().
(function (root, factory) {
  const made = factory(root.LB);
  if (typeof module === 'object' && module.exports) module.exports = made;
  else { root.LBWordMock = made; made.create().install(root); }
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';
  // The engine is reached through what the page holds at the moment of use: in a page the
  // imitation is injected before the engine's scripts have run.
  const lazy = read => new Proxy({}, { get: (target, key) => read()[key] });
  function create() {
    const LB = lazy(() => globalThis.LB), X = lazy(() => globalThis.LB.xml);
    const state = { pkg: null, url: '', name: 'Document1', mode: 'ReadWrite', selection: null, selected: null, parts: [], fail: {}, calls: [] };
    const touch = () => state.pkg.touch('word/document.xml');
    const guard = name => {
      if (!state.fail[name]) return;
      const message = state.fail[name];
      delete state.fail[name];
      throw new Error(message);
    };

    // ---- the text of the document, as one string with places --------------------------------
    const slotsOf = () => {
      const slots = [];
      let offset = 0;
      for (const node of X.findAll(state.pkg.doc, child => child.name === 'w:t')) {
        const text = X.allText(node);
        slots.push({ node, start: offset, end: offset + text.length });
        offset += text.length;
      }
      return slots;
    };
    const textBetween = (start, end) => slotsOf().filter(slot => slot.end > start && slot.start < end)
      .map(slot => X.allText(slot.node).slice(Math.max(0, start - slot.start), Math.min(slot.end, end) - slot.start)).join('');
    const paragraphOf = node => { for (let at = node; at; at = at.parent) if (at.name === 'w:p') return at; return null; };
    const rangeOfNode = (node, slots) => {
      const own = X.findAll(node, child => child.name === 'w:t').map(child => slots.find(slot => slot.node === child)).filter(Boolean);
      return own.length ? { start: own[0].start, end: own[own.length - 1].end } : null;
    };

    // Puts a control around a stretch of the document's text: whole paragraphs make one at
    // block level, as Word does; part of a paragraph makes an inline one.
    function mark(start, end) {
      const pkg = state.pkg, slots = slotsOf(), inside = slots.filter(slot => slot.end > start && slot.start < end);
      if (!inside.length) throw new Error('The selection is empty.');
      const top = node => { while (node.parent && node.parent.name !== 'w:body') node = node.parent; return node; };
      const controlAround = (content, rPr) => {
        const pr = X.element('w:sdtPr', [], []);
        if (rPr) X.append(pr, X.clone(rPr));
        X.append(pr, X.element('w:alias', [['w:val', '']], []));
        X.append(pr, X.element('w:tag', [['w:val', '']], []));
        X.append(pr, X.element('w:id', [['w:val', LB.docx.nextId(pkg.doc)]], []));
        const sdt = X.element('w:sdt', [], [pr, content]);
        pr.parent = sdt;
        content.parent = sdt;
        return sdt;
      };
      for (const slot of inside) for (let at = slot.node.parent; at && at.name !== 'w:body'; at = at.parent) {
        if (at.name === 'w:sdt') throw new Error('The selection lies in something the imitation does not mark: an existing control.');
      }
      const first = paragraphOf(inside[0].node), last = paragraphOf(inside[inside.length - 1].node);
      let sdt;
      if (first !== last) {
        if (start > rangeOfNode(first, slots).start || end < rangeOfNode(last, slots).end) throw new Error('The imitation marks whole paragraphs, or part of one paragraph.');
        const body = X.first(pkg.doc, 'w:document', 'w:body'), nodes = X.children(body);
        const from = nodes.indexOf(top(first)), to = nodes.indexOf(top(last));
        for (const node of nodes.slice(from, to + 1)) for (const child of X.findAll(node, item => item.name === 'w:t')) {
          const slot = slots.find(item => item.node === child);
          if (slot.start < start || slot.end > end) throw new Error('The selection takes only part of a table.');
        }
        const content = X.element('w:sdtContent', [], []);
        for (const node of nodes.slice(from, to + 1)) { X.detach(node); X.append(content, node); }
        sdt = controlAround(content);
        body.children.splice(from, 0, sdt);
        sdt.parent = body;
      } else {
        const paragraph = first, runs = inside.map(slot => slot.node.parent);
        if (runs.some(run => !run || run.name !== 'w:r' || run.parent !== paragraph)) throw new Error('The selection lies in something the imitation does not mark: a table, a hyperlink or an existing control.');
        const simple = run => { const held = run.children.filter(child => child.type === 'element'); return held.filter(child => child.name === 'w:t').length === 1 && held.every(child => child.name === 'w:rPr' || child.name === 'w:t'); };
        if (runs.some(run => !simple(run))) throw new Error('The selection covers a run that holds more than text.');
        const textOf = run => X.first(run, 'w:t');
        const setRunText = (run, value) => {
          const node = X.textElement('w:t', value), old = textOf(run);
          run.children.splice(run.children.indexOf(old), 1, node);
          node.parent = run;
        };
        const split = (run, at) => {
          const text = X.allText(textOf(run)), tail = X.clone(run);
          setRunText(tail, text.slice(at));
          setRunText(run, text.slice(0, at));
          X.insertAfter(paragraph, tail, run);
          return tail;
        };
        let firstRun = runs[0];
        const lastRun = runs[runs.length - 1], cut = end - inside[inside.length - 1].start;
        // What the selection starts and ends in is cut in two, so that the control takes whole runs.
        if (cut < X.allText(textOf(lastRun)).length) split(lastRun, cut);
        if (start > inside[0].start) firstRun = split(firstRun, start - inside[0].start);
        const wanted = runs.map(run => run === runs[0] ? firstRun : run);
        const nodes = X.children(paragraph), from = nodes.indexOf(firstRun), to = nodes.indexOf(lastRun);
        if (nodes.slice(from, to + 1).some(node => !wanted.includes(node))) throw new Error('The selection skips something between its runs.');
        const content = X.element('w:sdtContent', [], []);
        for (const node of nodes.slice(from, to + 1)) { X.detach(node); X.append(content, node); }
        sdt = controlAround(content, X.first(firstRun, 'w:rPr'));
        paragraph.children.splice(from, 0, sdt);
        sdt.parent = paragraph;
      }
      touch();
      return sdt;
    }

    // ---- what the pane is given --------------------------------------------------------------------
    const control = sdt => {
      const pr = () => X.first(sdt, 'w:sdtPr');
      return {
        get id() { return X.attr(X.first(pr(), 'w:id'), 'w:val'); },
        get tag() { const node = X.first(pr(), 'w:tag'); return node ? X.attr(node, 'w:val') || '' : ''; },
        set tag(value) { const node = X.first(pr(), 'w:tag') || X.append(pr(), X.element('w:tag', [], [])); X.setAttr(node, 'w:val', String(value)); touch(); },
        get title() { const node = X.first(pr(), 'w:alias'); return node ? X.attr(node, 'w:val') || '' : ''; },
        set title(value) { LB.docx.titled({ sdt, pr: pr() }, String(value)); touch(); },
        get text() { const content = X.first(sdt, 'w:sdtContent'); return content ? X.textOf(content) : ''; },
        load() { return this; },
        delete(keepContents) {
          guard('delete');
          if (keepContents) LB.edit.unwrap(sdt); else X.detach(sdt);
          touch();
        },
        select() { state.selected = this.id; state.selection = rangeOfNode(sdt, slotsOf()); },
        getRange() {
          const at = rangeOfNode(sdt, slotsOf());
          return {
            load() { return this; },
            get text() { return at ? textBetween(at.start, at.end) : ''; },
            select() { state.selection = at; },
            insertText(value) {
              // The text of the range gives way to what is put in; only what the tests do is imitated.
              const slots = slotsOf(), first = slots.find(slot => slot.start <= at.start && slot.end > at.start);
              const node = X.textElement('w:t', X.allText(first.node).slice(0, at.start - first.start) + String(value));
              first.node.parent.children.splice(first.node.parent.children.indexOf(first.node), 1, node);
              node.parent = first.node.parent;
              for (const slot of slots.slice(slots.indexOf(first) + 1)) if (slot.start < at.end) X.detach(slot.node);
              touch();
            },
          };
        },
      };
    };
    const controls = () => LB.docx.controls(state.pkg.doc).map(node => control(node.sdt));
    const collection = test => {
      const own = {
        get items() { return controls().filter(item => test(item)); },
        load() { return own; },
        getFirst() { return own.items[0] || null; },
      };
      return own;
    };
    const range = (start, end) => ({
      get text() { return start < 0 ? '' : textBetween(start, end); },
      load() { return this; },
      insertContentControl() { guard('insertContentControl'); if (start < 0) throw new Error('Nothing is selected.'); return control(mark(start, end)); },
    });

    const namespaceOf = xml => {
      const match = /<([A-Za-z_][\w.-]*)\s[^>]*?xmlns\s*=\s*"([^"]+)"/.exec(xml.replace(/^<\?xml[^>]*\s*\?>/s, '').trim());
      return match ? match[2] : '';
    };
    // A part goes into the package the way Word stores it, so that the file carries it.
    function storePart(item, remove) {
      const pkg = state.pkg, custom = name => /^customXml\/[^/]+\.xml$/.test(name);
      const name = item.name || (item.name = 'customXml/item' + (Math.max(0, ...pkg.names().filter(custom).map(part => Number((/item(\d+)\.xml$/.exec(part) || [])[1]) || 0)) + 1) + '.xml');
      if (remove) { pkg.deletePart(name); return; }
      pkg.putXml(name, X.parse(item.xml));
      const rels = pkg.root('word/_rels/document.xml.rels') || pkg.putXml('word/_rels/document.xml.rels', X.parse('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'));
      const type = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml', target = '../' + name;
      if (!X.children(rels, 'Relationship').some(node => X.attr(node, 'Type') === type && X.attr(node, 'Target') === target)) {
        const top = Math.max(0, ...X.children(rels, 'Relationship').map(node => Number((/^rId(\d+)$/.exec(X.attr(node, 'Id') || '') || [])[1]) || 0));
        X.append(rels, X.element('Relationship', [['Id', 'rId' + (top + 1)], ['Type', type], ['Target', target]], []));
        pkg.touch('word/_rels/document.xml.rels');
      }
    }
    const part = item => item && {
      get id() { return item.id; },
      getXml() { guard('getXml'); return { value: item.xml }; },
      setXml(xml) { guard('setXml'); item.xml = String(xml); storePart(item, false); },
      delete() { guard('customXmlParts.delete'); storePart(item, true); state.parts = state.parts.filter(other => other !== item); },
    };
    let made = 0;
    const customXmlParts = {
      get items() { return state.parts.map(part); },
      add(xml) {
        guard('customXmlParts.add');
        const item = { id: '{' + LB.newId(16).match(/.{8}/g).join('-') + '}', xml: String(xml) };
        state.parts.push(item);
        made++;
        storePart(item, false);
        return part(item);
      },
      getByNamespace: ns => {
        const own = { get items() { return state.parts.filter(item => namespaceOf(item.xml) === ns).map(part); }, load() { return own; } };
        return own;
      },
      getById: id => part(state.parts.find(item => item.id === id)),
    };

    const context = () => ({
      document: {
        get url() { return state.url; },
        get mode() { return state.mode; },
        getSelection() { guard('getSelection'); return state.selection ? range(state.selection.start, state.selection.end) : range(-1, -1); },
        contentControls: Object.assign(collection(() => true), { getByTag: tag => collection(item => item.tag === tag), getById: id => collection(item => item.id === id).items[0] || null }),
        customXmlParts,
      },
      sync: async () => {},
    });

    const bytes = async () => LB.zip.writeZip(state.pkg.entries());

    // ---- what a test drives it with ------------------------------------------------------------------
    // The paragraphs of the document as places in its text: where each begins and ends, counted
    // the way the selection counts characters.
    const paragraphPlaces = () => {
      const slots = slotsOf(), places = [];
      for (const paragraph of X.findAll(state.pkg.doc, node => node.name === 'w:p')) {
        // A paragraph inside a drawing lies in a run of another one: it is not a line of its own.
        let nested = false;
        for (let at = paragraph.parent; at && !nested; at = at.parent) nested = at.name === 'w:p';
        if (nested) continue;
        const own = X.findAll(paragraph, node => node.name === 'w:t').map(node => slots.find(slot => slot.node === node)).filter(Boolean);
        places.push(own.length ? { text: own.map(slot => X.allText(slot.node)).join(''), start: own[0].start, end: own[own.length - 1].end } : { text: '', start: -1, end: -1 });
      }
      return places;
    };
    // What is selected, as a test says it: by place in the text, by a piece of text (in the whole
    // document, or in the first paragraph that starts with "in", first after a piece named in
    // "after"), or by the paragraphs it spans.
    const select = where => {
      const places = paragraphPlaces();
      const paragraphStarting = prefix => {
        const index = places.findIndex(place => place.text.trim().startsWith(prefix));
        if (index < 0) throw new Error('No paragraph starts with: ' + prefix);
        return index;
      };
      if (where.start != null) state.selection = { start: where.start, end: where.end };
      else if (where.find && where.in) {
        const place = places[paragraphStarting(where.in)];
        let at = where.after ? place.text.indexOf(where.after) : -1;
        if (at < 0) at = -1; else at += where.after.length - 1;
        for (let n = 0; n < (where.nth || 1); n++) at = place.text.indexOf(where.find, at + 1);
        if (at < 0) throw new Error('Not found in the paragraph: ' + where.find);
        state.selection = { start: place.start + at, end: place.start + at + where.find.length };
      } else if (where.find) {
        const text = slotsOf().map(slot => X.allText(slot.node)).join('');
        let at = where.after ? text.indexOf(where.after) : -1;
        if (at < 0) at = -1; else at += where.after.length - 1;
        for (let n = 0; n < (where.nth || 1); n++) at = text.indexOf(where.find, at + 1);
        if (at < 0) throw new Error('Not found in the document: ' + where.find);
        state.selection = { start: at, end: at + where.find.length };
      } else {
        const from = paragraphStarting(where.from), to = paragraphStarting(where.to);
        state.selection = { start: places[from].start, end: places[to].end };
      }
      return state.selection;
    };
    const open = async (file, url, name) => {
      state.pkg = await LB.docx.open(file);
      state.url = url == null ? '' : url;
      state.name = name || (url || 'Document1').split('/').pop();
      state.selection = null;
      state.selected = null;
      state.parts = [];
      const meta = LB.docx.metadata(state.pkg);
      if (meta) state.parts.push({ id: '{' + LB.newId(16).match(/.{8}/g).join('-') + '}', name: meta.part, xml: X.serialize(state.pkg.root(meta.part)) });
      return state;
    };

    const driver = {
      state, open, select, context, bytes,
      controls: () => controls().map(item => ({ id: item.id, tag: item.tag, title: item.title, text: item.text })),
      text: () => X.textOf(state.pkg.doc, true),
      fail: (method, message) => { state.fail[method] = message; },
      setMode: mode => { state.mode = mode; },
      // Office and Word as office.js hands them to the page.
      install(window) {
        const host = { host: 'Word', platform: 'Mac' };
        let initialize;
        const office = {
          HostType: { Word: 'Word' }, PlatformType: { PCMacintosh: 'Mac', PCWindows: 'Win32' },
          DocumentMode: { ReadWrite: 'ReadWrite', ReadOnly: 'ReadOnly' },
          FileType: { Compressed: 'compressed', Text: 'text', Pdf: 'pdf' },
          CoercionType: { Text: 'text', OOXml: 'ooxml' },
          get initialize() { return initialize; },
          set initialize(fn) { initialize = fn; if (typeof fn === 'function') setTimeout(fn, 0); },
          onReady(arg) {
            if (typeof arg === 'function') setTimeout(() => arg(host), 0);
            return Promise.resolve(host);
          },
          context: {
            host: 'Word', platform: 'Mac', displayLanguage: 'ru-RU',
            requirements: { isSetSupported: () => true },
            document: {
              get url() { return state.url; },
              get mode() { return state.mode; },
              getFilePropertiesAsync(callback) { setTimeout(() => callback({ status: 'succeeded', value: { url: state.url } }), 0); },
              getFileAsync(type, options, callback) {
                const done = typeof options === 'function' ? options : callback;
                (async () => {
                  try {
                    const data = await bytes();
                    const file = {
                      sliceCount: 1,
                      getSliceAsync(index, next) {
                        let text = '';
                        for (let at = 0; at < data.length; at += 8192) text += String.fromCharCode(...data.subarray(at, at + 8192));
                        setTimeout(() => next({ status: 'succeeded', value: { index, data: text } }), 0);
                      },
                      closeAsync(next) { if (next) setTimeout(() => next({ status: 'succeeded' }), 0); },
                    };
                    setTimeout(() => done({ status: 'succeeded', value: file }), 0);
                  } catch (error) { setTimeout(() => done({ status: 'failed', error }), 0); }
                })();
              },
              setSelectedDataAsync() {},
              addHandlerAsync(type, handler, options, callback) { if (typeof callback === 'function') callback({ status: 'succeeded' }); },
            },
          },
        };
        const word = {
          run: async callback => callback(context()),
          ContentControlType: { RichText: 'RichText' },
          InsertLocation: { Replace: 'Replace', End: 'End' },
        };
        Object.defineProperty(window, 'Office', { value: office, writable: true, configurable: true });
        Object.defineProperty(window, 'Word', { value: word, writable: true, configurable: true });
        Object.defineProperty(window, '__mockWord', { value: driver, writable: true, configurable: true });
      },
    };
    return driver;
  }

  return { create };
});
