// License Builder — marked templates and document assembly at the package level.
// A build changes only what the markup names: the content of fields, the rights zone, and — when
// a block needs them — numbering, styles and relationships. Every other part of the template
// package stays byte for byte as it was.
(function (root) {
  'use strict';
  const LB = root.LB, X = LB.xml;
  const DOC_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
  const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
  const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const LB_NS = 'urn:licensebuilder:metadata';
  const FIELD = 'LBV_', ZONE = 'LBP_RIGHTS_ARTICLE_3';
  const HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';
  // Attributes that identify a list definition without changing how it numbers.
  const UNSIGNED = ['w:abstractNumId', 'w:nsid', 'w:tmpl', 'w:tplc', 'w:tentative', 'w16cid:durableId'];
  const REFERENCES = /^w:(footnoteReference|endnoteReference|commentReference|commentRangeStart|commentRangeEnd)$/;
  // Child order WordprocessingML prescribes; Word expects children in it.
  const PPR_ORDER = ['pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'framePr', 'widowControl', 'numPr', 'suppressLineNumbers', 'pBdr', 'shd', 'tabs',
    'suppressAutoHyphens', 'kinsoku', 'wordWrap', 'overflowPunct', 'topLinePunct', 'autoSpaceDE', 'autoSpaceDN', 'bidi', 'adjustRightInd', 'snapToGrid', 'spacing',
    'ind', 'contextualSpacing', 'mirrorIndents', 'suppressOverlap', 'jc', 'textDirection', 'textAlignment', 'textboxTightWrap', 'outlineLvl', 'divId', 'cnfStyle', 'rPr',
    'sectPr', 'pPrChange'];
  const RPR_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint', 'noProof',
    'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect', 'bdr', 'shd', 'fitText', 'vertAlign',
    'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath'];
  const SDTPR_ORDER = ['rPr', 'alias', 'tag', 'id', 'lock', 'placeholder', 'temporary', 'showingPlcHdr', 'dataBinding', 'label'];
  // What makes a run look like the template's text: the face, the size and the language.
  const TYPE_FACE = ['w:rFonts', 'w:sz', 'w:szCs', 'w:lang'];

  const isElement = node => node.type === 'element';
  const named = name => node => node.type === 'element' && node.name === name;
  const val = node => node ? X.attr(node, 'w:val') : undefined;
  const sameBytes = (a, b) => a === b || a.length === b.length && a.every((byte, i) => byte === b[i]);
  const bodyOf = doc => X.first(doc, 'w:document', 'w:body');
  // What a block or a zone holds: the paragraphs and tables of a body, without its section settings.
  const contentOf = body => (body ? X.children(body) : []).filter(node => node.name !== 'w:sectPr');
  const hasText = node => !!X.textOf(node).trim();
  const listLevel = paragraph => Number(val(X.first(paragraph, 'w:pPr', 'w:numPr', 'w:ilvl'))) || 0;

  class Package {
    constructor(parts) { this.parts = parts; this.xml = new Map(); this.changed = new Set(); this.order = [...parts.keys()]; }

    // A parsed XML part, or null when the package has none.
    part(name) {
      if (!this.xml.has(name)) {
        const bytes = this.parts.get(name);
        if (!bytes) return null;
        this.xml.set(name, X.parse(LB.zip.decodeText(bytes)));
      }
      return this.xml.get(name);
    }

    root(name) { const doc = this.part(name); return doc && doc.children.find(isElement) || null; }

    get doc() { return this.part('word/document.xml'); }

    // A part goes back into the package as it came unless a caller has marked it as changed.
    touch(name) { this.changed.add(name); return this.part(name); }

    putXml(name, doc) { this.xml.set(name, doc); this.changed.add(name); this.parts.delete(name); }

    deletePart(name) { this.parts.delete(name); this.xml.delete(name); this.changed.delete(name); }

    names() { return [...new Set([...this.order, ...this.parts.keys(), ...this.xml.keys()])]; }

    // Package entries in writing order: the content types first, then the original order, new parts last.
    entries() {
      const out = [];
      for (const name of this.names()) {
        if (this.changed.has(name) && this.xml.has(name)) out.push([name, LB.zip.encodeText(X.serializePart(this.xml.get(name)))]);
        else if (this.parts.has(name)) out.push([name, this.parts.get(name)]);
      }
      return out.filter(entry => entry[0] === '[Content_Types].xml').concat(out.filter(entry => entry[0] !== '[Content_Types].xml'));
    }
  }

  async function open(bytes) {
    const parts = await LB.zip.readZip(bytes);
    if (!parts.has('word/document.xml')) throw new LB.LbError('docx', 'Файл не является документом Word в формате DOCX.');
    return new Package(parts);
  }

  // Every content control of a document part, in document order.
  function controls(doc) {
    return X.findAll(doc, named('w:sdt')).map(sdt => {
      const pr = X.first(sdt, 'w:sdtPr') || X.element('w:sdtPr'), content = X.first(sdt, 'w:sdtContent');
      const paragraphs = content ? X.children(content, 'w:p') : [];
      return { sdt, pr, content, paragraphs, tag: val(X.first(pr, 'w:tag')) || '', title: val(X.first(pr, 'w:alias')) || '',
        id: val(X.first(pr, 'w:id')) || '', blockLevel: paragraphs.length > 0, example: content ? X.textOf(content) : '' };
    });
  }

  // ---- package plumbing: parts a package may or may not have yet ---------------------
  function ensurePart(pkg, name, xml) {
    if (!pkg.part(name) && !pkg.parts.has(name)) pkg.putXml(name, X.parse(xml));
    return pkg.touch(name) && pkg.root(name);
  }
  const contentTypes = pkg => ensurePart(pkg, '[Content_Types].xml', `${HEAD}<Types xmlns="${CT_NS}"/>`);
  const documentRels = pkg => ensurePart(pkg, 'word/_rels/document.xml.rels', `${HEAD}<Relationships xmlns="${PKG_REL}"/>`);

  function ensureOverride(pkg, partName, contentType) {
    const types = pkg.root('[Content_Types].xml');
    if (!types || !X.children(types, 'Override').some(node => X.attr(node, 'PartName') === partName)) {
      X.append(contentTypes(pkg), X.element('Override', [['PartName', partName], ['ContentType', contentType]], []));
    }
  }

  function nextRelId(rels) {
    let top = 0;
    for (const node of X.children(rels, 'Relationship')) {
      const match = /^rId(\d+)$/.exec(X.attr(node, 'Id') || '');
      if (match) top = Math.max(top, Number(match[1]));
    }
    return 'rId' + (top + 1);
  }

  function ensureRelationship(pkg, type, target) {
    const rels = pkg.root('word/_rels/document.xml.rels');
    if (!rels || !X.children(rels, 'Relationship').some(node => X.attr(node, 'Type') === type && X.attr(node, 'Target') === target)) {
      const own = documentRels(pkg);
      X.append(own, X.element('Relationship', [['Id', nextRelId(own)], ['Type', type], ['Target', target]], []));
    }
  }

  // ---- the add-in's metadata, stored as a custom XML part -----------------------------
  const isCustomXml = name => /^customXml\/[^/]+\.xml$/.test(name);

  function metadata(pkg) {
    for (const name of pkg.names()) {
      if (!isCustomXml(name)) continue;
      const rootNode = pkg.root(name);
      if (rootNode && rootNode.name === 'lb' && X.attr(rootNode, 'xmlns') === LB_NS) {
        try { return { part: name, data: JSON.parse(X.allText(rootNode)) }; }
        catch (error) { throw new LB.LbError('metadata', `Служебные данные шаблона (${name}) повреждены.`); }
      }
    }
    return null;
  }

  // Store or replace the metadata of a package.
  function setMetadata(pkg, data) {
    const current = metadata(pkg);
    const taken = pkg.names().filter(isCustomXml).map(name => Number((/item(\d+)\.xml$/.exec(name) || [])[1]) || 0);
    const name = current ? current.part : `customXml/item${Math.max(0, ...taken) + 1}.xml`;
    const body = JSON.stringify(data, null, 1).replace(/&/g, '&amp;').replace(/</g, '&lt;');
    pkg.putXml(name, X.parse(`${HEAD}<lb xmlns="${LB_NS}">${body}</lb>`));
    if (!current) {
      ensureRelationship(pkg, DOC_REL + 'customXml', '../' + name);
      const types = pkg.root('[Content_Types].xml');
      if (!types || !X.children(types, 'Default').some(node => X.attr(node, 'Extension') === 'xml')) ensureOverride(pkg, '/' + name, 'application/xml');
    }
    return name;
  }

  // The words the template itself writes in front of a field, when they are the lead-in of the
  // authority ("… действующего на основании ___"): the value then holds the rest of the sentence.
  // Read from the document, so that a template marked in the pane — where nobody writes this
  // down — is built as rightly as a prepared one.
  function leadIn(control) {
    for (let paragraph = control.sdt; paragraph; paragraph = paragraph.parent) {
      if (paragraph.name !== 'w:p') continue;
      let before = '';
      for (const text of X.findAll(paragraph, named('w:t'))) {
        for (let node = text; node; node = node.parent) if (node === control.sdt) return /действующ\S*\s+на\s+основании[\s:—–-]*$/i.test(before) ? 'действующего на основании' : '';
        before += X.allText(text);
      }
      return '';
    }
    return '';
  }

  // ---- what a template and a block hold ---------------------------------------------------
  function describeTemplate(pkg) {
    const meta = metadata(pkg), data = meta && meta.data || {};
    const fields = new Map();
    let zone = false, zoneNumbered = false;
    for (const control of controls(pkg.doc)) {
      if (control.tag === ZONE) { zone = true; zoneNumbered = control.paragraphs.some(node => X.first(node, 'w:pPr', 'w:numPr')); continue; }
      if (!control.tag.startsWith(FIELD)) continue;
      const entry = fields.get(control.tag) || { tag: control.tag, title: '', key: control.tag.slice(4), count: 0, example: '', multiline: false, required: true, phrase: '', occurrences: [] };
      entry.count++;
      entry.occurrences.push({ id: control.id, text: LB.cleanText(control.example).slice(0, 200) });
      entry.title = entry.title || control.title;
      if (!entry.example.trim()) entry.example = control.example;
      entry.multiline = entry.multiline || control.blockLevel && control.paragraphs.length > 1;
      entry.phrase = entry.phrase || leadIn(control);
      fields.set(control.tag, entry);
    }
    for (const [tag, props] of Object.entries(data.fields || {})) {
      const entry = fields.get(tag);
      if (!entry) continue;
      if (props.title) entry.title = props.title;
      if (props.required != null) entry.required = props.required !== false;
      // The metadata may make a field of several lines; it cannot make one line of a control that holds several paragraphs.
      if (props.multiline) entry.multiline = true;
      if (props.key) entry.key = props.key;
      if (props.phrase) entry.phrase = props.phrase;
      if (Array.isArray(props.wrap) && props.wrap.length === 2) entry.wrap = props.wrap;
    }
    return { kind: data.kind || null, title: data.title || '', source: data.source || null, zone, zoneNumbered,
      fields: [...fields.values()], paragraphs: X.findAll(pkg.doc, named('w:p')).length, text: X.textOf(pkg.doc, true) };
  }

  // What a rights block holds.
  function describeBlock(pkg) {
    const nodes = contentOf(bodyOf(pkg.doc));
    const meta = metadata(pkg);
    return { paragraphs: nodes.filter(named('w:p')).length, tables: nodes.filter(named('w:tbl')).length,
      text: nodes.map(node => X.textOf(node)).filter(Boolean).join('\n'), empty: !nodes.some(hasText),
      title: meta && meta.data.title || '', source: meta && meta.data.source || null,
      fields: controls(pkg.doc).filter(control => control.tag.startsWith(FIELD)).map(control => {
        const props = meta && meta.data.fields && meta.data.fields[control.tag] || {};
        return { tag: control.tag, key: control.tag.slice(4), title: props.title || control.title, example: control.example, required: props.required !== false };
      }) };
  }

  function paragraphsText(doc) { return X.findAll(doc, named('w:p')).map(paragraph => X.textOf(paragraph, true).replace(/\r$/, '')); }

  // The name a control goes by in the program, written where WordprocessingML keeps it.
  function titled(control, title) {
    let pr = X.first(control.sdt, 'w:sdtPr');
    if (!pr) { pr = X.element('w:sdtPr', [], []); control.sdt.children.unshift(pr); pr.parent = control.sdt; }
    let alias = X.first(pr, 'w:alias');
    if (!alias) alias = place(pr, X.element('w:alias', [], []), SDTPR_ORDER);
    X.setAttr(alias, 'w:val', title);
    return control;
  }

  // A number no other control of the document has.
  function nextId(doc) { return String(Math.max(100000000, ...controls(doc).map(control => Number(control.id) || 0)) + 1); }

  // A paragraph's identity with every field reduced to its tag: used to prove what a zone holds.
  function fingerprint(node) {
    if (node.type !== 'element') return node.type === 'text' ? node.text : '';
    if (node.name === 'w:sdt') return `<${val(X.first(node, 'w:sdtPr', 'w:tag')) || ''}>`;
    if (node.name === 'w:pPr' || node.name === 'w:rPr' || node.name === 'w:bookmarkStart' || node.name === 'w:bookmarkEnd' || node.name === 'w:proofErr') return '';
    return node.children.map(fingerprint).join('');
  }

  // Leftovers a finished document must not show: technical markers and unfilled blanks.
  // A blank followed by a slash is a signature line and stays.
  function scan(doc) {
    const issues = { markers: [], blanks: [], signatureLines: 0, emptyFields: [] };
    X.findAll(doc, named('w:p')).forEach((paragraph, index) => {
      const text = X.textOf(paragraph, true);
      if (/\{\{|\}\}|\[\[|\]\]|LB[VP]_[A-Za-z0-9]/.test(text)) issues.markers.push({ paragraph: index, text: text.trim().slice(0, 120) });
      for (const match of text.matchAll(/(?<!_)_+(?!_)(\s*\/)?/g)) {
        if (match[0].length - (match[1] || '').length < 2) continue;
        if (match[1]) issues.signatureLines++;
        else issues.blanks.push({ paragraph: index, text: text.trim().slice(0, 120) });
      }
    });
    for (const control of controls(doc)) {
      if (control.tag.startsWith(FIELD) && !hasText(control.sdt)) issues.emptyFields.push(control.title || control.tag);
    }
    return issues;
  }

  // ---- paths and relationships of a package ----------------------------------------------
  function relsPath(part) { const at = part.lastIndexOf('/'); return `${part.slice(0, at + 1)}_rels/${part.slice(at + 1)}.rels`; }
  function baseDir(part) { return part.slice(0, part.lastIndexOf('/') + 1); }
  function resolvePart(dir, target) {
    const out = [];
    for (const segment of (dir + target).split('/')) { if (segment === '..') out.pop(); else if (segment && segment !== '.') out.push(segment); }
    return out.join('/');
  }
  function relativePath(dir, part) {
    const from = dir.split('/').filter(Boolean), to = part.split('/');
    let common = 0;
    while (common < from.length && from[common] === to[common]) common++;
    return [...from.slice(common).map(() => '..'), ...to.slice(common)].join('/');
  }

  // A child at its prescribed place.
  function place(parent, node, order) {
    const rank = order.indexOf(node.name.slice(2));
    const later = X.children(parent).find(child => { const position = order.indexOf(child.name.slice(2)); return position < 0 || position > rank; });
    return later ? X.insertBefore(parent, node, later) : X.append(parent, node);
  }

  // What makes a list definition the same list. Word stamps a list with an id when the list is
  // created and keeps it in every copy, so copies made from one document share it; a definition
  // without one is known by what it does.
  function listKey(abstract) {
    const nsid = val(X.first(abstract, 'w:nsid'));
    return nsid ? `nsid:${nsid}` : X.canonical(abstract, UNSIGNED);
  }

  // The list definitions of a package, with the instances that use each: null without a numbering part.
  function listIndex(pkg) {
    const rootNode = pkg.root('word/numbering.xml');
    if (!rootNode) return null;
    const index = new Map(), byNum = new Map();
    // Definitions that number the same way share one entry, whichever id the file gives them.
    for (const abstract of X.children(rootNode, 'w:abstractNum')) {
      const key = listKey(abstract), id = X.attr(abstract, 'w:abstractNumId');
      const entry = index.get(key) || { key, abstractNumId: id, abstractNumIds: [], nums: [] };
      entry.abstractNumIds.push(id);
      index.set(key, entry);
    }
    for (const num of X.children(rootNode, 'w:num')) {
      const item = { numId: X.attr(num, 'w:numId'), uses: 0 };
      const entry = [...index.values()].find(candidate => candidate.abstractNumIds.includes(val(X.first(num, 'w:abstractNumId'))));
      if (entry) entry.nums.push(item);
      byNum.set(item.numId, item);
    }
    for (const paragraph of X.findAll(pkg.doc, named('w:p'))) {
      const item = byNum.get(val(X.first(paragraph, 'w:pPr', 'w:numPr', 'w:numId')));
      if (item) item.uses++;
    }
    return { rootNode, index };
  }

  // One template package being filled and extended.
  class Assembly {
    constructor(pkg) {
      this.pkg = pkg;
      this.numberingCache = new Map();
      this.styleCache = new Map();
      this.relationCache = new Map();
      this.controlId = Math.max(100000000, ...controls(pkg.doc).map(control => Number(control.id) || 0));
      this.zoneItem = null;
      this.renumbered = 0;
    }

    lists() {
      if (this.pkg.root('word/numbering.xml')) return listIndex(this.pkg);
      this.pkg.putXml('word/numbering.xml', X.parse(`${HEAD}<w:numbering xmlns:w="${W_NS}"/>`));
      ensureRelationship(this.pkg, DOC_REL + 'numbering', 'numbering.xml');
      ensureOverride(this.pkg, '/word/numbering.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml');
      return listIndex(this.pkg);
    }

    // The key of the list a block paragraph belongs to, or null when it has none.
    definition(source, numId) {
      const sourceRoot = source.root('word/numbering.xml');
      const num = sourceRoot && X.children(sourceRoot, 'w:num').find(node => X.attr(node, 'w:numId') === numId);
      const abstract = num && X.children(sourceRoot, 'w:abstractNum').find(node => X.attr(node, 'w:abstractNumId') === val(X.first(num, 'w:abstractNumId')));
      return abstract ? listKey(abstract) : null;
    }

    // The list a block paragraph joins: the template's own instance of the same definition when
    // it has one (so numbering carries on), otherwise a copy of the block's definition.
    listFor(source, oldNumId) {
      let cache = this.numberingCache.get(source);
      if (!cache) { cache = new Map(); this.numberingCache.set(source, cache); }
      if (cache.has(oldNumId)) return cache.get(oldNumId);
      const key = this.definition(source, oldNumId);
      let result = null;
      if (key) {
        const { rootNode, index } = this.lists();
        let entry = index.get(key);
        if (!entry) {
          this.pkg.touch('word/numbering.xml');
          const sourceRoot = source.root('word/numbering.xml');
          const copy = X.clone(X.children(sourceRoot, 'w:abstractNum').find(node => listKey(node) === key));
          for (const attribute of UNSIGNED) X.removeAttr(copy, attribute);
          const abstractNumId = String(Math.max(0, ...[...index.values()].flatMap(item => item.abstractNumIds.map(Number))) + 1);
          X.setAttr(copy, 'w:abstractNumId', abstractNumId);
          // List definitions precede their instances in the part.
          const last = X.children(rootNode, 'w:abstractNum').pop();
          if (last) X.insertAfter(rootNode, copy, last); else { rootNode.children.unshift(copy); copy.parent = rootNode; }
          entry = { key, abstractNumId, abstractNumIds: [abstractNumId], nums: [] };
          index.set(key, entry);
        }
        if (!entry.nums.length) {
          this.pkg.touch('word/numbering.xml');
          const numId = String(Math.max(0, ...X.children(rootNode, 'w:num').map(node => Number(X.attr(node, 'w:numId')) || 0)) + 1);
          entry.nums.push({ numId, uses: 0 });
          X.append(rootNode, X.element('w:num', [['w:numId', numId]], [X.element('w:abstractNumId', [['w:val', entry.abstractNumId]], [])]));
        }
        result = entry.nums.slice().sort((a, b) => b.uses - a.uses)[0].numId;
      }
      cache.set(oldNumId, result);
      return result;
    }

    // ---- relationships and parts -------------------------------------------------------
    relationship(source, oldId) {
      let cache = this.relationCache.get(source);
      if (!cache) { cache = new Map(); this.relationCache.set(source, cache); }
      if (cache.has(oldId)) return cache.get(oldId);
      const rels = source.part(relsPath('word/document.xml'));
      const rel = rels && X.children(rels.children.find(isElement), 'Relationship').find(node => X.attr(node, 'Id') === oldId);
      let result = null;
      if (rel) {
        const type = X.attr(rel, 'Type'), target = X.attr(rel, 'Target'), mode = X.attr(rel, 'TargetMode');
        const present = this.pkg.root('word/_rels/document.xml.rels');
        const same = mode === 'External' && X.children(present, 'Relationship').find(node => X.attr(node, 'Type') === type && X.attr(node, 'Target') === target && X.attr(node, 'TargetMode') === mode);
        result = same ? X.attr(same, 'Id') : null;
        if (!same) {
          const own = documentRels(this.pkg);
          result = nextRelId(own);
          // A part of the block is copied next to the template's own parts; a link stays a link.
          const ownTarget = mode === 'External' ? target : relativePath('word/', this.copyPart(source, resolvePart('word/', target)));
          X.append(own, X.element('Relationship', [['Id', result], ['Type', type], ['Target', ownTarget], ...(mode ? [['TargetMode', mode]] : [])], []));
        }
      }
      cache.set(oldId, result);
      return result;
    }

    copyPart(source, from) {
      const data = source.parts.get(from);
      if (!data) throw new LB.LbError('block-content', `В блоке прав не найдена часть пакета: ${from}.`);
      let name = from;
      if (this.pkg.parts.has(name) && !sameBytes(this.pkg.parts.get(name), data)) {
        const dot = from.lastIndexOf('.'), stem = from.slice(0, dot), extension = from.slice(dot);
        for (let n = 2; this.pkg.parts.has(name); n++) name = `${stem}-${n}${extension}`;
      }
      if (!this.pkg.parts.has(name) && !this.pkg.xml.has(name)) {
        this.pkg.parts.set(name, data);
        this.copyTypes(source, from, name);
        this.copyRelationships(source, from, name);
      }
      return name;
    }

    copyTypes(source, from, name) {
      const own = this.pkg.root('[Content_Types].xml'), foreign = source.root('[Content_Types].xml');
      if (!foreign) return;
      const override = X.children(foreign, 'Override').find(node => X.attr(node, 'PartName') === '/' + from);
      if (override) { ensureOverride(this.pkg, '/' + name, X.attr(override, 'ContentType')); return; }
      const extension = name.slice(name.lastIndexOf('.') + 1);
      if (!own || !X.children(own, 'Default').some(node => X.attr(node, 'Extension') === extension)) {
        const known = X.children(foreign, 'Default').find(node => X.attr(node, 'Extension') === extension);
        if (known) X.append(contentTypes(this.pkg), X.clone(known)); else ensureOverride(this.pkg, '/' + name, 'application/xml');
      }
    }

    copyRelationships(source, from, name) {
      const foreign = source.part(relsPath(from));
      if (!foreign) return;
      const entries = X.children(foreign.children.find(isElement), 'Relationship');
      if (!entries.length) return;
      const own = X.element('Relationships', [['xmlns', PKG_REL]], []);
      for (const rel of entries) {
        let target = X.attr(rel, 'Target');
        const mode = X.attr(rel, 'TargetMode');
        if (mode !== 'External') target = relativePath(baseDir(name), this.copyPart(source, resolvePart(baseDir(from), target)));
        X.append(own, X.element('Relationship', [['Id', X.attr(rel, 'Id')], ['Type', X.attr(rel, 'Type')], ['Target', target], ...(mode ? [['TargetMode', mode]] : [])], []));
      }
      this.pkg.putXml(relsPath(name), X.parse(X.serialize(own)));
    }

    style(source, styleId) {
      let cache = this.styleCache.get(source);
      if (!cache) { cache = new Map(); this.styleCache.set(source, cache); }
      if (cache.has(styleId)) return cache.get(styleId);
      const foreign = source.root('word/styles.xml');
      const definition = foreign && X.children(foreign, 'w:style').find(node => X.attr(node, 'w:styleId') === styleId);
      let result = definition ? styleId : null;
      const present = definition && this.pkg.root('word/styles.xml');
      if (definition && !(present && X.children(present, 'w:style').some(node => X.attr(node, 'w:styleId') === styleId))) {
        const own = ensurePart(this.pkg, 'word/styles.xml', `${HEAD}<w:styles xmlns:w="${W_NS}"/>`);
        ensureRelationship(this.pkg, DOC_REL + 'styles', 'styles.xml');
        ensureOverride(this.pkg, '/word/styles.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml');
        const copy = X.clone(definition);
        X.append(own, copy);
        for (const reference of ['w:basedOn', 'w:next', 'w:link']) {
          const node = X.first(copy, reference), referred = val(node);
          if (!referred) continue;
          const mapped = this.style(source, referred);
          if (mapped) X.setAttr(node, 'w:val', mapped); else X.detach(node);
        }
        result = styleId;
      }
      cache.set(styleId, result);
      return result;
    }

    // ---- blocks -------------------------------------------------------------------------
    // A paragraph of a renumbered block takes the format of the template's own article items;
    // only its character emphasis and its depth in the list remain its own.
    adoptItemFormat(paragraph, depth) {
      const model = this.zoneItem;
      const pPr = X.clone(model.pPr);
      for (const node of X.children(pPr, 'w:sectPr').concat(X.children(pPr, 'w:pPrChange'))) X.detach(node);
      X.setAttr(X.first(pPr, 'w:numPr', 'w:ilvl'), 'w:val', String(model.level + depth));
      const old = X.first(paragraph, 'w:pPr');
      if (old) X.detach(old);
      paragraph.children.unshift(pPr);
      pPr.parent = paragraph;
      for (const run of X.findAll(paragraph, named('w:r'))) {
        let rPr = X.first(run, 'w:rPr');
        if (!rPr) { rPr = X.element('w:rPr', [], []); run.children.unshift(rPr); rPr.parent = run; }
        for (const name of TYPE_FACE) {
          const own = X.first(rPr, name), face = X.first(model.rPr, name);
          if (own) X.detach(own);
          if (face) place(rPr, X.clone(face), RPR_ORDER);
        }
      }
      this.renumbered++;
    }

    // The paragraphs and tables of one rights block, made at home in the template.
    importBlock(source, listMode) {
      const nodes = contentOf(bodyOf(source.doc)).map(node => X.clone(node));
      if (!nodes.length || !nodes.some(hasText)) throw new LB.LbError('empty-block', 'Выбранный блок прав пуст.');
      const elements = nodes.flatMap(node => [node, ...X.descendants(node)]);
      if (elements.some(node => REFERENCES.test(node.name))) throw new LB.LbError('block-content', 'Блок прав содержит сноски или примечания: вставить его в договор автоматически нельзя.');
      // Paragraphs the template renumbers become items of its own list; the rest keep their lists.
      const items = new Set(), levels = nodes.filter(node => node.name === 'w:p').map(listLevel);
      const base = levels.length ? Math.min(...levels) : 0;
      if (listMode === 'article' && this.zoneItem) for (const node of nodes) if (node.name === 'w:p' && hasText(node)) items.add(node);
      for (const node of elements) {
        const numPr = X.first(node, 'w:pPr', 'w:numPr');
        if (numPr && !items.has(node)) {
          const mapped = this.listFor(source, val(X.first(numPr, 'w:numId')));
          if (mapped == null) X.detach(numPr); else X.setAttr(X.first(numPr, 'w:numId'), 'w:val', mapped);
        }
        for (const [name, value] of node.attributes.slice()) {
          if (!name.startsWith('r:')) continue;  // a relationship reference
          const mapped = this.relationship(source, value);
          if (mapped == null) X.removeAttr(node, name); else X.setAttr(node, name, mapped);
        }
        for (const name of ['w:pStyle', 'w:rStyle', 'w:tblStyle']) {
          const reference = X.first(node, name);
          if (!reference) continue;
          const mapped = this.style(source, X.attr(reference, 'w:val'));
          if (mapped == null) X.detach(reference); else X.setAttr(reference, 'w:val', mapped);
        }
        if (node.name === 'w:bookmarkStart' || node.name === 'w:bookmarkEnd') X.detach(node);
        if (node.name === 'w:sdtPr') {
          // Ids are unique in a document: an imported control gets one of the template's own.
          const id = X.first(node, 'w:id') || place(node, X.element('w:id', [], []), SDTPR_ORDER);
          X.setAttr(id, 'w:val', String(++this.controlId));
        }
      }
      for (const node of items) this.adoptItemFormat(node, listLevel(node) - base);
      return nodes;
    }

    // ---- fields and the zone ---------------------------------------------------------------
    // Run properties for a value: the field's first formatted run, the control's own, or the paragraph mark's.
    valueProperties(control) {
      const run = X.descendants(control.content || control.sdt).find(node => node.name === 'w:r' && X.first(node, 'w:rPr') && X.first(node, 'w:rPr').children.length);
      const pr = run ? X.first(run, 'w:rPr') : X.first(control.pr, 'w:rPr') || X.first(control.sdt.parent, 'w:pPr', 'w:rPr');
      if (!pr) return null;
      const copy = X.clone(pr);
      for (const node of X.children(copy)) if (/^(w:highlight|rPrChange|w:ins|w:del|w:moveFrom|w:moveTo)$/.test(node.name)) X.detach(node);
      return copy;
    }

    valueRun(control, text) {
      const run = X.element('w:r', [], []), pr = this.valueProperties(control);
      if (pr) X.append(run, pr);
      if (text !== '') X.append(run, X.textElement('w:t', text));
      return run;
    }

    fillField(control, value) {
      const name = control.title || control.tag;
      if (!control.content) throw new LB.LbError('field', `Поле «${name}» повреждено.`);
      if (control.paragraphs.length) {
        if (X.children(control.content).some(node => node.name !== 'w:p')) throw new LB.LbError('field', `Поле «${name}» охватывает таблицу: заполните его в Word.`);
        // One paragraph per line; a line past the template's own lines repeats the last line's format.
        X.replaceChildren(control.content, value.replace(/\n+$/, '').split('\n').map((line, index) => {
          const proto = control.paragraphs[Math.min(index, control.paragraphs.length - 1)];
          const paragraph = X.clone(proto);
          for (const node of X.children(paragraph).slice()) if (node.name !== 'w:pPr') X.detach(node);
          X.append(paragraph, this.valueRun({ content: proto, pr: control.pr, sdt: control.sdt }, line));
          return paragraph;
        }));
      } else {
        const run = this.valueRun(control, '');
        value.split('\n').forEach((line, index) => {
          if (index) X.append(run, X.element('w:br', [], []));
          if (line) X.append(run, X.textElement('w:t', line));
        });
        X.replaceChildren(control.content, [run]);
      }
    }

    // Replace the rights zone with the chosen blocks. A block whose lists the template does not
    // know is numbered as items of the zone's own list, in the template's own item format.
    fillZone(control, blocks) {
      const paragraphs = control.paragraphs;
      const first = X.first(control.sdt, 'w:p');
      let model = paragraphs.find(node => X.first(node, 'w:pPr', 'w:numPr'));
      if (!model && first) {
        // A zone made by hand carries no list: take the list of the nearest numbered paragraph before it.
        const all = X.findAll(this.pkg.doc, named('w:p'));
        for (let index = all.indexOf(first) - 1; index >= 0 && !model; index--) if (X.first(all[index], 'w:pPr', 'w:numPr')) model = all[index];
      }
      const pPr = model && X.first(model, 'w:pPr');
      const run = model && X.descendants(model).find(node => node.name === 'w:r' && hasText(node) && X.first(node, 'w:rPr'));
      this.zoneItem = pPr && X.first(pPr, 'w:numPr') ? { pPr, level: listLevel(model), rPr: run ? X.first(run, 'w:rPr') : X.first(pPr, 'w:rPr') } : null;
      const nodes = [];
      for (const block of blocks) nodes.push(...this.importBlock(block.source, block.list));
      // A zone, like a body, ends with a paragraph.
      if (!nodes.length || nodes[nodes.length - 1].name !== 'w:p') {
        const paragraph = X.clone(model || paragraphs[0] || X.element('w:p', [], []));
        for (const node of X.children(paragraph).slice()) if (node.name !== 'w:pPr') X.detach(node);
        nodes.push(paragraph);
      }
      X.replaceChildren(control.content, nodes);
    }

    // The main text at the given size: every run set in the template's dominant size.
    applyBodyFontSize(points) {
      const half = String(Math.round(points * 2));
      if (!(Number(half) >= 2)) throw new LB.LbError('font-size', 'Недопустимый размер текста.');
      const counts = new Map();
      for (const run of X.findAll(this.pkg.doc, named('w:r'))) {
        if (!hasText(run)) continue;
        const size = val(X.first(run, 'w:rPr', 'w:sz'));
        if (size != null) counts.set(size, (counts.get(size) || 0) + 1);
      }
      if (!counts.size) return 0;
      const dominant = [...counts].sort((a, b) => b[1] - a[1])[0][0];
      if (dominant === half) return 0;
      let changed = 0;
      for (const node of X.descendants(this.pkg.doc)) {
        if (node.name !== 'w:sz' && node.name !== 'w:szCs' || X.attr(node, 'w:val') !== dominant) continue;
        const owner = node.parent && node.parent.parent;
        if (!owner || !['w:r', 'w:pPr', 'w:sdtPr', 'w:sdtEndPr', 'w:rPrDefault'].includes(owner.name)) continue;
        X.setAttr(node, 'w:val', half);
        changed++;
      }
      return changed;
    }

    // Built documents go to other people: they carry neither the add-in reference of this
    // computer nor the working notes of the template.
    stripWorkingParts() {
      const meta = metadata(this.pkg);
      const gone = name => name.startsWith('word/webextensions/') || !!meta && name === meta.part;
      for (const name of this.pkg.names()) if (gone(name)) this.pkg.deletePart(name);
      // The references to what is gone follow it; a part nothing was removed from stays as it was.
      const refs = [
        ['word/_rels/document.xml.rels', 'Relationship', node => /\/(webExtension|taskpanes)$/.test(X.attr(node, 'Type')) || !!meta && X.attr(node, 'Type') === DOC_REL + 'customXml' && resolvePart('word/', X.attr(node, 'Target')) === meta.part],
        ['[Content_Types].xml', 'Override', node => gone((X.attr(node, 'PartName') || '').slice(1))],
      ];
      for (const [name, tag, drops] of refs) {
        const part = this.pkg.part(name);
        if (!part) continue;
        for (const node of X.children(part.children.find(isElement), tag)) if (drops(node)) { X.detach(node); this.pkg.touch(name); }
      }
    }
  }

  // How a block joins article 3: unchanged when the template knows every list it uses, otherwise
  // as items of the zone's own list.
  function listModeFor(template, block) {
    const index = listIndex(template);
    const assembly = new Assembly(template);
    const numbered = contentOf(bodyOf(block.doc)).filter(node => node.name === 'w:p' && X.first(node, 'w:pPr', 'w:numPr'));
    const known = node => { const key = assembly.definition(block, val(X.first(node, 'w:pPr', 'w:numPr', 'w:numId'))); return key && index && index.index.has(key); };
    return numbered.length && numbered.every(known) ? 'keep' : 'article';
  }

  // Fill a marked template: fields with their values, the rights zone with the chosen blocks.
  async function build(input) {
    const pkg = await open(input.template);
    pkg.touch('word/document.xml');
    const assembly = new Assembly(pkg);
    const blocks = [];
    for (const block of input.blocks || []) blocks.push({ source: await open(block.bytes), list: block.list || 'keep' });
    const zone = controls(pkg.doc).find(control => control.tag === ZONE);
    const report = { fields: {}, zone: null, renumbered: 0, fontResized: 0 };
    if (zone) {
      assembly.fillZone(zone, blocks);
      const expected = blocks.flatMap(block => contentOf(bodyOf(block.source.doc)).map(fingerprint));
      const actual = X.children(zone.content).map(fingerprint);
      // The closing paragraph of an empty zone or of a zone ending with a table holds no text.
      while (actual.length > expected.length && !actual[actual.length - 1]) actual.pop();
      report.zone = { blocks: blocks.length, paragraphs: X.children(zone.content, 'w:p').length, list: !!assembly.zoneItem,
        onlySelectedBlocks: expected.length === actual.length && expected.every((item, index) => item === actual[index]) };
      report.renumbered = assembly.renumbered;
    }
    for (const control of controls(pkg.doc)) {
      if (!control.tag.startsWith(FIELD)) continue;
      const value = input.values[control.tag];
      if (value === undefined) {
        if (input.options && input.options.allowUnfilled) continue;
        throw new LB.LbError('unfilled', `Нет значения для поля «${control.title || control.tag}».`);
      }
      assembly.fillField(control, LB.cleanText(String(value)));
      report.fields[control.tag] = (report.fields[control.tag] || 0) + 1;
    }
    const options = input.options || {};
    if (options.bodyFontSize) report.fontResized = assembly.applyBodyFontSize(options.bodyFontSize);
    if (options.stripWorkingParts !== false) assembly.stripWorkingParts();
    report.scan = scan(pkg.doc);
    return { bytes: await LB.zip.writeZip(pkg.entries()), report, text: X.textOf(pkg.doc, true) };
  }

  // Only the original STF fee grid. Keep the table width and merged total cell aligned.
  function fitFeeColumn(table) {
    const grid = X.first(table, 'w:tblGrid');
    const cols = grid && X.children(grid, 'w:gridCol');
    if (!cols || cols.map(col => X.attr(col, 'w:w')).join() !== '421,2693,4252,1985') return;
    const rows = X.children(table, 'w:tr');
    if (!rows.length || !X.textOf(rows[0]).includes('вознаграждения')) return;
    const widths = [421, 2693, 3637, 2600];
    cols.forEach((col, i) => X.setAttr(col, 'w:w', String(widths[i])));
    for (const row of rows) {
      let start = 0;
      for (const cell of X.children(row, 'w:tc')) {
        const end = start + (Number(val(X.first(cell, 'w:tcPr', 'w:gridSpan'))) || 1);
        const width = X.first(cell, 'w:tcPr', 'w:tcW');
        if (width && X.attr(width, 'w:type') === 'dxa') {
          X.setAttr(width, 'w:w', String(widths.slice(start, end).reduce((a, b) => a + b, 0)));
        }
        start = end;
      }
    }
  }

  // Word stores the previous section's layout on its closing paragraph.
  async function combine(documents) {
    const pkg = await open(documents[0].bytes);
    const body = bodyOf(pkg.touch('word/document.xml'));
    const assembly = new Assembly(pkg);
    for (const document of documents.slice(1)) {
      const source = await open(document.bytes);
      for (const [key, value] of source.root('word/document.xml').attributes) {
        if (key.startsWith('xmlns:') && !X.attr(body.parent, key)) X.setAttr(body.parent, key, value);
      }
      const previous = X.first(body, 'w:sectPr') || X.element('w:sectPr');
      if (previous.parent) X.detach(previous);
      const last = X.children(body).at(-1);
      const end = last && last.name === 'w:p' && !X.first(last, 'w:pPr', 'w:sectPr')
        ? last : X.append(body, X.element('w:p'));
      let props = X.first(end, 'w:pPr');
      if (!props) {
        props = X.element('w:pPr');
        if (end.children.length) X.insertBefore(end, props, end.children[0]); else X.append(end, props);
      }
      X.append(props, previous);
      for (const node of assembly.importBlock(source, 'keep')) {
        if (node.name === 'w:tbl') fitFeeColumn(node);
        X.append(body, node);
      }
      const layout = X.first(bodyOf(source.doc), 'w:sectPr');
      const section = layout ? X.clone(layout) : X.element('w:sectPr');
      const type = X.first(section, 'w:type');
      if (type) X.setAttr(type, 'w:val', 'nextPage');
      for (const ref of X.children(section)) {
        const id = X.attr(ref, 'r:id');
        if (id) X.setAttr(ref, 'r:id', assembly.relationship(source, id));
      }
      X.append(body, section);
    }
    return LB.zip.writeZip(pkg.entries());
  }

  Object.assign(LB, { docx: { FIELD, ZONE, LB_NS, open, Package, controls, metadata, setMetadata, describeTemplate, describeBlock, paragraphsText, fingerprint, scan, listModeFor, build, combine, titled, nextId, Assembly } });
})(typeof globalThis !== 'undefined' ? globalThis : this);
