// License Builder — changes to the markup of a document, made on the package itself.
// The field catalogue works on the saved templates this way; in the document the user has open
// the pane makes the same changes through Word (see lb-word.js), and the two agree on the result.
(function (root) {
  'use strict';
  const LB = root.LB, X = LB.xml;
  const SCHEMA = 'licensebuilder/metadata/1';
  const ROLES = [['contract', 'Договор'], ['invoice', 'Счёт'], ['act', 'Акт']];
  // The control the pane puts around a selection in Word before a block is cut out of it.
  const CUT = 'LBP_CUT';

  const clean = value => String(value == null ? '' : value).replace(/\s+/g, ' ').trim();
  const isField = control => control.tag.startsWith(LB.docx.FIELD);

  // What a package says about itself, in the shape the program writes.
  function metaOf(pkg) {
    const found = LB.docx.metadata(pkg), data = found && found.data && typeof found.data === 'object' ? found.data : {};
    const fields = {};
    if (data.fields && typeof data.fields === 'object') for (const [tag, props] of Object.entries(data.fields)) if (props && typeof props === 'object') fields[tag] = { ...props };
    return { schema: SCHEMA, kind: data.kind || '', title: data.title || '', source: data.source && typeof data.source === 'object' ? data.source : null, fields };
  }

  // A field named as the licence form names its fields is that field, whatever it is called elsewhere.
  function knownField(title) {
    const wanted = clean(title).toLowerCase();
    if (!wanted) return null;
    const entry = Object.entries(LB.fields.KEYS).find(([, known]) => known.label.toLowerCase() === wanted);
    return entry ? { key: entry[0], tag: LB.docx.FIELD + entry[0], label: entry[1].label } : null;
  }

  // The place the rights zone takes, with what it holds; null where the document has none.
  function zoneOf(pkg) {
    const control = LB.docx.controls(pkg.doc).find(node => node.tag === LB.docx.ZONE);
    if (!control) return null;
    return { id: control.id, paragraphs: control.paragraphs.length, numbered: control.paragraphs.some(node => X.first(node, 'w:pPr', 'w:numPr')),
      text: clean(control.example).slice(0, 200) };
  }

  // Everything the pane shows of one document: its metadata, its fields with every occurrence,
  // its rights zone and the text of its paragraphs.
  function describe(pkg) {
    return { meta: metaOf(pkg), fields: LB.docx.describeTemplate(pkg).fields, zone: zoneOf(pkg), paragraphs: LB.docx.paragraphsText(pkg.doc) };
  }

  // What the metadata says of a field; a field named in the document is written there once,
  // and an occurrence made later joins it.
  function entry(data, tag, title, props) {
    const known = knownField(title);
    data.fields = data.fields && typeof data.fields === 'object' ? data.fields : {};
    data.fields[tag] = { title: clean(title), required: true, multiline: false, ...(data.fields[tag] || {}), ...(props || {}) };
    if (known && known.tag === tag) data.fields[tag].key = known.key;
    return data.fields[tag];
  }
  function mark(pkg, tag, title, props) {
    const data = metaOf(pkg);
    entry(data, tag, title, props);
    LB.docx.setMetadata(pkg, data);
    return data.fields[tag];
  }

  // The name of a field, in every place it is written.
  function rename(pkg, tag, title) {
    const name = clean(title);
    if (!name) throw new LB.LbError('field', 'Название поля не может быть пустым.');
    let found = false;
    for (const control of LB.docx.controls(pkg.doc)) if (control.tag === tag) { LB.docx.titled(control, name); found = true; }
    const data = metaOf(pkg);
    if (data.fields[tag]) data.fields[tag].title = name;
    LB.docx.setMetadata(pkg, data);
    if (found) pkg.touch('word/document.xml');
    return found;
  }

  // Whether a field has to be filled, whether it holds several lines.
  function setProps(pkg, tag, patch) {
    const data = metaOf(pkg);
    data.fields[tag] = { ...(data.fields[tag] || { title: '', required: true, multiline: false }), ...patch };
    LB.docx.setMetadata(pkg, data);
    return data.fields[tag];
  }

  // A control without the control: what it held stays in the document as it was.
  function unwrap(sdt) {
    const parent = sdt.parent, content = X.first(sdt, 'w:sdtContent');
    let at = parent.children.indexOf(sdt);
    X.detach(sdt);
    if (!content) return;
    for (const node of content.children.slice()) {
      X.detach(node);
      parent.children.splice(at++, 0, node);
      node.parent = parent;
    }
  }

  // The tag comes off every control that carries it; the text of each one stays.
  function removeTag(pkg, tag) {
    let removed = 0;
    for (const control of LB.docx.controls(pkg.doc)) if (control.tag === tag) { unwrap(control.sdt); removed++; }
    if (removed) {
      const data = metaOf(pkg);
      delete data.fields[tag];
      LB.docx.setMetadata(pkg, data);
      pkg.touch('word/document.xml');
    }
    return removed;
  }

  // The package as a file again.
  async function save(pkg) { return LB.zip.writeZip(pkg.entries()); }

  // A document as a template of the library: it says what it is and where it came from.
  async function template(bytes, info) {
    const pkg = await LB.docx.open(bytes);
    const data = metaOf(pkg);
    data.kind = info.kind;
    if (info.title != null) data.title = clean(info.title);
    data.source = info.source === undefined ? data.source || null : info.source;
    LB.docx.setMetadata(pkg, data);
    return { bytes: await save(pkg), ...describe(pkg) };
  }

  // A block of rights cut out of a document: the document's package with nothing in its body
  // but what the marker control holds. The pane puts that control around the selection in Word.
  async function cutBlock(bytes, info) {
    const pkg = await LB.docx.open(bytes);
    const marker = LB.docx.controls(pkg.doc).find(control => control.tag === CUT);
    if (!marker) throw new LB.LbError('cut', 'В документе не найден выделенный фрагмент.');
    const body = X.first(pkg.doc, 'w:document', 'w:body');
    const hasText = node => !!X.textOf(node).trim();
    let nodes;
    if (marker.paragraphs.length) {
      nodes = marker.paragraphs.map(node => X.clone(node));
    } else {
      // A fragment of one paragraph: that paragraph, with nothing in it but the fragment.
      if (!marker.sdt.parent || marker.sdt.parent.name !== 'w:p') throw new LB.LbError('cut', 'Выделенный фрагмент нельзя сделать блоком прав.');
      const paragraph = X.clone(marker.sdt.parent), properties = X.first(paragraph, 'w:pPr');
      X.replaceChildren(paragraph, properties ? [properties] : []);
      for (const node of X.children(marker.content || X.element('w:sdtContent', [], []))) X.append(paragraph, X.clone(node));
      nodes = [paragraph];
    }
    if (!nodes.some(hasText)) throw new LB.LbError('empty-block', 'Выделенный фрагмент пуст.');
    for (const node of nodes) for (const section of X.findAll(node, child => child.name === 'w:sectPr')) X.detach(section);
    // A section break in a table ends the section; what follows the block is its own settings.
    const settings = X.first(body, 'w:sectPr');
    X.replaceChildren(body, nodes.concat(nodes[nodes.length - 1].name !== 'w:p' ? [X.element('w:p', [], [])] : [], settings ? [X.clone(settings)] : []));
    return asBlock(pkg, info);
  }

  // A document as a block of rights: it says what it is called and where it came from, and
  // carries nothing of the add-in this computer put into the document it was made from.
  async function block(bytes, info) {
    return asBlock(await LB.docx.open(bytes), info);
  }
  async function asBlock(pkg, info) {
    pkg.touch('word/document.xml');
    const origin = info.source === undefined ? metaOf(pkg).source || null : info.source;
    new LB.docx.Assembly(pkg).stripWorkingParts();
    LB.docx.setMetadata(pkg, { schema: SCHEMA, kind: 'rights-block', title: clean(info.title), source: origin });
    return { bytes: await save(pkg), ...LB.docx.describeBlock(pkg) };
  }

  Object.assign(LB, { edit: { SCHEMA, ROLES, CUT, metaOf, entry, block, knownField, zoneOf, describe, mark, rename, setProps, unwrap, removeTag, save, template, cutBlock } });
})(typeof globalThis !== 'undefined' ? globalThis : this);
