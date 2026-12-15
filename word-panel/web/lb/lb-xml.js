// License Builder — a small XML DOM for WordprocessingML.
// Word documents need no DTD and only the five built-in entities, so a compact reader and writer
// cover them in the browser and in Node alike, with namespace prefixes kept exactly as written.
(function (root) {
  'use strict';
  const LB = root.LB;

  function element(name, attributes, children) {
    return { type: 'element', name, attributes: attributes || [], children: children || [], parent: null };
  }

  function attr(node, name) {
    for (const pair of node.attributes) if (pair[0] === name) return pair[1];
    return undefined;
  }

  function setAttr(node, name, value) {
    for (const pair of node.attributes) if (pair[0] === name) { pair[1] = value; return; }
    node.attributes.push([name, value]);
  }

  function removeAttr(node, name) {
    node.attributes = node.attributes.filter(pair => pair[0] !== name);
  }

  function append(parent, child) {
    child.parent = parent; parent.children.push(child); return child;
  }

  function detach(child) {
    const siblings = child.parent.children;
    siblings.splice(siblings.indexOf(child), 1);
    child.parent = null;
  }

  function insertBefore(parent, node, anchor) {
    node.parent = parent; parent.children.splice(parent.children.indexOf(anchor), 0, node); return node;
  }

  function insertAfter(parent, node, anchor) {
    node.parent = parent; parent.children.splice(parent.children.indexOf(anchor) + 1, 0, node); return node;
  }

  function replaceChildren(parent, nodes) {
    for (const child of parent.children.slice()) detach(child);
    for (const node of nodes) append(parent, node);
  }

  function children(node, name) {
    return name ? node.children.filter(child => child.type === 'element' && child.name === name) : node.children;
  }

  function first(node, ...names) {
    let current = node;
    for (const name of names) {
      current = current && current.children.find(child => child.type === 'element' && child.name === name);
    }
    return current || null;
  }

  function findAll(node, predicate, out) {
    out = out || [];
    for (const child of node.children) {
      if (child.type !== 'element') continue;
      if (predicate(child)) out.push(child);
      findAll(child, predicate, out);
    }
    return out;
  }

  function clone(node, parent) {
    const copy = { type: node.type, parent: parent || null };
    if (node.type === 'element') {
      copy.name = node.name; copy.attributes = node.attributes.map(pair => pair.slice());
      copy.children = node.children.map(child => clone(child, copy));
    } else copy.text = node.text;
    return copy;
  }

  function descendants(node) { return findAll(node, () => true); }

  // Every text character of a node, in any XML vocabulary.
  function allText(node) {
    if (node.type === 'text' || node.type === 'cdata') return node.text;
    return node.type === 'element' ? node.children.map(allText).join('') : '';
  }

  // Text of a WordprocessingML node: its w:t values, with tabs and breaks when asked for.
  function textOf(node, withMarks) {
    let out = '';
    for (const child of node.children) {
      if (child.type === 'text') continue; // WordprocessingML keeps no text between elements
      if (child.type !== 'element') continue;
      if (child.name === 'w:t') out += child.children.map(part => part.text || '').join('');
      else if (withMarks && child.name === 'w:tab') out += '\t';
      else if (withMarks && child.name === 'w:br' || withMarks && child.name === 'w:cr') out += '\n';
      else if (child.name !== 'w:sdtPr' && child.name !== 'w:sdtEndPr' && child.name !== 'w:pPr' && child.name !== 'w:rPr') out += textOf(child, withMarks);
    }
    return out;
  }

  function textElement(name, value) {
    const node = element(name, [], []);
    node.children.push({ type: 'text', text: value, parent: node });
    if (/^\s|\s$/.test(value)) setAttr(node, 'xml:space', 'preserve');
    return node;
  }

  const NAMED = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
  function decode(value) {
    return value.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);/g, (whole, body) => {
      if (body.charAt(0) !== '#') {
        if (!(body in NAMED)) throw new LB.LbError('xml', 'Неизвестная XML-сущность: ' + body);
        return NAMED[body];
      }
      const code = body.charAt(1).toLowerCase() === 'x' ? parseInt(body.slice(2), 16) : Number(body.slice(1));
      if (!Number.isFinite(code) || code < 32 && code !== 9 && code !== 10 && code !== 13) throw new LB.LbError('xml', 'Недопустимый символ в XML');
      return String.fromCodePoint(code);
    });
  }

  // What the text holds at a place is looked at by slicing: the Office library Word loads
  // replaces String.prototype.startsWith with one that ignores the place.
  const at = (source, index, piece) => source.slice(index, index + piece.length) === piece;

  function parse(xml) {
    const source = String(xml);
    const size = source.length;
    const doc = element('#document', [], []);
    let current = doc;
    let index = 0;
    const addText = text => { if (text) append(current, { type: 'text', text: decode(text), parent: current }); };
    while (index < size) {
      const open = source.indexOf('<', index);
      if (open < 0) { addText(source.slice(index)); break; }
      addText(source.slice(index, open));
      if (at(source, open, '<!--')) {
        const end = source.indexOf('-->', open + 4);
        if (end < 0) throw new LB.LbError('xml', 'Незакрытый XML-комментарий');
        append(current, { type: 'comment', text: source.slice(open + 4, end), parent: current }); index = end + 3;
      } else if (at(source, open, '<![CDATA[')) {
        const end = source.indexOf(']]>', open + 9);
        if (end < 0) throw new LB.LbError('xml', 'Незакрытая секция CDATA');
        append(current, { type: 'cdata', text: source.slice(open + 9, end), parent: current }); index = end + 3;
      } else if (at(source, open, '<?')) {
        const end = source.indexOf('?>', open + 2);
        if (end < 0) throw new LB.LbError('xml', 'Незакрытая XML-инструкция');
        append(current, { type: 'pi', text: source.slice(open + 2, end), parent: current }); index = end + 2;
      } else if (at(source, open, '<!')) {
        // A document type declaration: skipped up to its closing bracket.
        let depth = 0, end = open;
        for (; end < size; end++) {
          const ch = source.charAt(end);
          if (ch === '[') depth++;
          if (ch === ']') depth--;
          if (ch === '>' && depth <= 0) break;
        }
        if (end >= size) throw new LB.LbError('xml', 'Незакрытое объявление типа документа');
        append(current, { type: 'doctype', text: source.slice(open + 2, end), parent: current }); index = end + 1;
      } else if (at(source, open, '</')) {
        const end = source.indexOf('>', open + 2);
        if (end < 0) throw new LB.LbError('xml', 'Незакрытый закрывающий тег');
        const name = source.slice(open + 2, end).trim();
        if (current.type !== 'element' || current.name !== name) throw new LB.LbError('xml', `Ожидался </${current.name}>, получен </${name}>`);
        current = current.parent; index = end + 1;
      } else {
        let cursor = open + 1;
        while (cursor < size && !/[\s/>]/.test(source.charAt(cursor))) cursor++;
        const name = source.slice(open + 1, cursor);
        if (!name) throw new LB.LbError('xml', 'Пустое имя тега');
        const node = element(name, [], []);
        let selfClosing = false, closed = false;
        while (cursor < size) {
          const ch = source.charAt(cursor);
          if (ch === '>') { cursor++; closed = true; break; }
          if (ch === '/') { selfClosing = true; cursor++; continue; }
          if (/\s/.test(ch)) { cursor++; continue; }
          let start = cursor;
          while (cursor < size && !/[\s=/>]/.test(source.charAt(cursor))) cursor++;
          const attrName = source.slice(start, cursor);
          while (cursor < size && /\s/.test(source.charAt(cursor))) cursor++;
          if (source.charAt(cursor) !== '=') throw new LB.LbError('xml', `У атрибута ${attrName} нет значения`);
          cursor++;
          while (cursor < size && /\s/.test(source.charAt(cursor))) cursor++;
          const quote = source.charAt(cursor++);
          if (quote !== '"' && quote !== "'") throw new LB.LbError('xml', `Значение атрибута ${attrName} не в кавычках`);
          const close = source.indexOf(quote, cursor);
          if (close < 0) throw new LB.LbError('xml', `Не закрыто значение атрибута ${attrName}`);
          // A literal tab or line break in an attribute value reads as one space.
          const raw = source.slice(cursor, close).replace(/[\t\n\r]/g, ' ');
          node.attributes.push([attrName, decode(raw)]);
          cursor = close + 1;
        }
        if (!closed) throw new LB.LbError('xml', `Не закрыт тег <${name}>`);
        append(current, node);
        if (!selfClosing) current = node;
        index = cursor;
      }
    }
    if (current !== doc) throw new LB.LbError('xml', `Не закрыт тег <${current.name}>`);
    return doc;
  }

  function escapeText(text) {
    return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }

  function escapeAttribute(text) {
    return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;').replace(/\t/g, '&#9;').replace(/\n/g, '&#10;').replace(/\r/g, '&#13;');
  }

  function serialize(node) {
    if (node.type === 'text') return escapeText(node.text);
    if (node.type === 'cdata') return `<![CDATA[${node.text}]]>`;
    if (node.type === 'comment') return `<!--${node.text}-->`;
    if (node.type === 'pi') return `<?${node.text}?>`;
    if (node.type === 'doctype') return `<!${node.text}>`;
    const attributes = node.attributes.map(pair => ` ${pair[0]}="${escapeAttribute(pair[1])}"`).join('');
    if (!node.children.length) return `<${node.name}${attributes}/>`;
    return `<${node.name}${attributes}>${node.children.map(serialize).join('')}</${node.name}>`;
  }

  // A Word document part: the XML declaration followed by the root element.
  function serializePart(doc) {
    const rootElement = doc.children.find(child => child.type === 'element');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n${serialize(rootElement)}`;
  }

  // Two elements are the same definition once identifying attributes are ignored.
  function canonical(node, ignored) {
    const attributes = node.attributes.filter(pair => !ignored.includes(pair[0]));
    const children = node.children.filter(child => child.type === 'element').map(child => canonical(child, ignored));
    return `<${node.name}${attributes.map(pair => ` ${pair[0]}="${escapeAttribute(pair[1])}"`).join('')}>${children.join('')}</${node.name}>`;
  }

  Object.assign(LB, { xml: { parse, serialize, serializePart, canonical, element, attr, setAttr, removeAttr, append, insertBefore, insertAfter, detach, replaceChildren, children, first, findAll, descendants, clone, textOf, allText, textElement } });
})(typeof globalThis !== 'undefined' ? globalThis : this);
