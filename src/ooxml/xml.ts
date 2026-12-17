import { ErrorCodes, ExcelMergeError } from '../shared/errors';

/**
 * Strict, minimal XML support for OOXML parts.
 *
 * - DOCTYPE declarations and entity references other than the five predefined ones and character
 *   references are rejected, so entity expansion and external entities can never happen.
 * - Elements keep their qualified names and attribute order, so a part can be edited and written back
 *   without losing namespace prefixes or markup compatibility attributes.
 * - `scanXml` is an event scanner for large parts (worksheet cell data); `parseXml` builds a DOM.
 */

export interface XmlElement {
  readonly kind: 'element';
  name: string;
  attrs: [string, string][];
  children: XmlNode[];
}

export interface XmlText {
  readonly kind: 'text';
  text: string;
}

/** Comments and processing instructions, kept verbatim. */
export interface XmlRaw {
  readonly kind: 'raw';
  readonly raw: string;
}

export type XmlNode = XmlElement | XmlText | XmlRaw;

export interface XmlHandlers {
  open(name: string, attrs: [string, string][], selfClosing: boolean): void;
  close(name: string): void;
  text(text: string): void;
  raw?(raw: string): void;
}

function unsafe(part: string): never {
  throw new ExcelMergeError(ErrorCodes.unsafeXml, `The workbook part ${part} declares a DOCTYPE or entity. These are never processed, for security.`, {
    filesChanged: false,
    nextStep: 'Open and save the workbook in Excel to normalise it, or resolve the conflict in Excel.',
  });
}

export function malformed(part: string, detail: string): never {
  throw new ExcelMergeError(ErrorCodes.malformedXml, `The workbook part ${part} is not valid (${detail}).`, {
    filesChanged: false,
    nextStep: 'Open and save the workbook in Excel to repair it, then try again.',
  });
}

const NAME_END = /[\s/>]/;

function decodeEntities(text: string, part: string): string {
  if (!text.includes('&')) {
    return text;
  }
  return text.replace(/&([^;&]*);?/g, (whole, body: string) => {
    if (!whole.endsWith(';')) {
      malformed(part, 'unterminated entity reference');
    }
    switch (body) {
      case 'lt':
        return '<';
      case 'gt':
        return '>';
      case 'amp':
        return '&';
      case 'quot':
        return '"';
      case 'apos':
        return "'";
    }
    const numeric = /^#(?:x([0-9a-fA-F]{1,6})|(\d{1,7}))$/.exec(body);
    if (numeric === null) {
      unsafe(part);
    }
    const code = numeric[1] !== undefined ? parseInt(numeric[1], 16) : Number(numeric[2]);
    const allowed = code === 0x9 || code === 0xa || code === 0xd || (code >= 0x20 && code <= 0xd7ff) || (code >= 0xe000 && code <= 0xfffd) || (code >= 0x10000 && code <= 0x10ffff);
    if (!allowed) {
      malformed(part, 'invalid character reference');
    }
    return String.fromCodePoint(code);
  });
}

/** Scans `xml`, calling `handlers` for each event. Checks nesting and rejects DOCTYPE and entities. */
export function scanXml(xml: string, part: string, handlers: XmlHandlers): void {
  const stack: string[] = [];
  let rootSeen = false;
  let i = xml.charCodeAt(0) === 0xfeff ? 1 : 0;
  const length = xml.length;
  while (i < length) {
    const lt = xml.indexOf('<', i);
    const textEnd = lt < 0 ? length : lt;
    if (textEnd > i) {
      const text = xml.slice(i, textEnd);
      if (stack.length > 0) {
        handlers.text(decodeEntities(text, part));
      } else if (text.trim() !== '') {
        malformed(part, 'text outside the root element');
      }
    }
    if (lt < 0) {
      break;
    }
    const next = xml[lt + 1];
    if (next === '?') {
      const end = xml.indexOf('?>', lt + 2);
      if (end < 0) {
        malformed(part, 'unterminated processing instruction');
      }
      const body = xml.slice(lt, end + 2);
      if (/^<\?xml[\s?]/.test(body)) {
        if (lt !== (xml.charCodeAt(0) === 0xfeff ? 1 : 0)) {
          malformed(part, 'misplaced XML declaration');
        }
        const encoding = /encoding\s*=\s*["']([^"']+)["']/.exec(body)?.[1];
        if (encoding !== undefined && !/^utf-?8$/i.test(encoding)) {
          malformed(part, `unsupported encoding ${encoding}`);
        }
      } else {
        handlers.raw?.(body);
      }
      i = end + 2;
      continue;
    }
    if (next === '!') {
      if (xml.startsWith('<!--', lt)) {
        const end = xml.indexOf('-->', lt + 4);
        if (end < 0) {
          malformed(part, 'unterminated comment');
        }
        handlers.raw?.(xml.slice(lt, end + 3));
        i = end + 3;
        continue;
      }
      if (xml.startsWith('<![CDATA[', lt)) {
        const end = xml.indexOf(']]>', lt + 9);
        if (end < 0 || stack.length === 0) {
          malformed(part, 'bad CDATA section');
        }
        handlers.text(xml.slice(lt + 9, end));
        i = end + 3;
        continue;
      }
      if (/^<!DOCTYPE/i.test(xml.slice(lt, lt + 9)) || xml.startsWith('<!ENTITY', lt)) {
        unsafe(part);
      }
      malformed(part, 'unexpected markup declaration');
    }
    if (next === '/') {
      const end = xml.indexOf('>', lt + 2);
      if (end < 0) {
        malformed(part, 'unterminated end tag');
      }
      const name = xml.slice(lt + 2, end).trim();
      if (stack.pop() !== name) {
        malformed(part, `mismatched end tag ${name}`);
      }
      handlers.close(name);
      i = end + 1;
      continue;
    }
    // Start tag.
    let p = lt + 1;
    while (p < length && !NAME_END.test(xml[p] as string)) {
      p++;
    }
    const name = xml.slice(lt + 1, p);
    if (name === '') {
      malformed(part, 'empty element name');
    }
    const attrs: [string, string][] = [];
    let selfClosing = false;
    for (;;) {
      while (p < length && /\s/.test(xml[p] as string)) {
        p++;
      }
      const ch = xml[p];
      if (ch === undefined) {
        malformed(part, 'unterminated start tag');
      }
      if (ch === '>') {
        p++;
        break;
      }
      if (ch === '/') {
        if (xml[p + 1] !== '>') {
          malformed(part, 'bad empty-element tag');
        }
        selfClosing = true;
        p += 2;
        break;
      }
      const eq = xml.indexOf('=', p);
      if (eq < 0) {
        malformed(part, 'attribute without value');
      }
      const attrName = xml.slice(p, eq).trim();
      let q = eq + 1;
      while (/\s/.test(xml[q] ?? '')) {
        q++;
      }
      const quote = xml[q];
      if (quote !== '"' && quote !== "'") {
        malformed(part, 'unquoted attribute value');
      }
      const close = xml.indexOf(quote, q + 1);
      if (close < 0 || attrName === '' || /[\s<>]/.test(attrName)) {
        malformed(part, 'bad attribute');
      }
      const rawValue = xml.slice(q + 1, close);
      if (rawValue.includes('<')) {
        malformed(part, 'attribute value contains <');
      }
      if (attrs.some((a) => a[0] === attrName)) {
        malformed(part, `duplicate attribute ${attrName}`);
      }
      attrs.push([attrName, decodeEntities(rawValue.replace(/[\t\n\r]/g, ' '), part)]);
      p = close + 1;
    }
    if (stack.length === 0) {
      if (rootSeen) {
        malformed(part, 'more than one root element');
      }
      rootSeen = true;
    }
    handlers.open(name, attrs, selfClosing);
    if (selfClosing) {
      handlers.close(name);
    } else {
      stack.push(name);
    }
    i = p;
  }
  if (stack.length > 0 || !rootSeen) {
    malformed(part, 'unexpected end of document');
  }
}

export function parseXml(xml: string, part: string): XmlElement {
  const stack: XmlElement[] = [];
  let root: XmlElement | undefined;
  scanXml(xml, part, {
    open(name, attrs) {
      const element: XmlElement = { kind: 'element', name, attrs, children: [] };
      const parent = stack[stack.length - 1];
      if (parent === undefined) {
        root = element;
      } else {
        parent.children.push(element);
      }
      stack.push(element);
    },
    close() {
      stack.pop();
    },
    text(text) {
      const parent = stack[stack.length - 1] as XmlElement;
      const last = parent.children[parent.children.length - 1];
      if (last?.kind === 'text') {
        last.text += text;
      } else {
        parent.children.push({ kind: 'text', text });
      }
    },
    raw(raw) {
      stack[stack.length - 1]?.children.push({ kind: 'raw', raw });
    },
  });
  return root as XmlElement;
}

const decoder = new TextDecoder('utf-8', { fatal: true });

export function decodeXml(bytes: Uint8Array, part: string): string {
  try {
    return decoder.decode(bytes);
  } catch {
    malformed(part, 'not valid UTF-8');
  }
}

export function parseXmlBytes(bytes: Uint8Array, part: string): XmlElement {
  return parseXml(decodeXml(bytes, part), part);
}

// ---------------------------------------------------------------------------------------------
// Serialisation
// ---------------------------------------------------------------------------------------------

export const XML_DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n';

export function escapeText(text: string): string {
  return text.replace(/[&<>]/g, (ch) => (ch === '&' ? '&amp;' : ch === '<' ? '&lt;' : '&gt;'));
}

export function escapeAttr(value: string): string {
  return value.replace(/[&<>"\t\n\r]/g, (ch) => {
    switch (ch) {
      case '&':
        return '&amp;';
      case '<':
        return '&lt;';
      case '>':
        return '&gt;';
      case '"':
        return '&quot;';
      case '\t':
        return '&#9;';
      case '\n':
        return '&#10;';
      default:
        return '&#13;';
    }
  });
}

/**
 * Serialises a node. `inject` lets the caller substitute the markup of specific elements (the
 * worksheet writer uses it to place a freshly built `sheetData`).
 */
export function serialize(node: XmlNode, inject?: (element: XmlElement) => string | undefined): string {
  if (node.kind === 'text') {
    return escapeText(node.text);
  }
  if (node.kind === 'raw') {
    return node.raw;
  }
  const injected = inject?.(node);
  if (injected !== undefined) {
    return injected;
  }
  let out = `<${node.name}`;
  for (const [name, value] of node.attrs) {
    out += ` ${name}="${escapeAttr(value)}"`;
  }
  if (node.children.length === 0) {
    return `${out}/>`;
  }
  out += '>';
  for (const child of node.children) {
    out += serialize(child, inject);
  }
  return `${out}</${node.name}>`;
}

export function serializeDocument(root: XmlElement, inject?: (element: XmlElement) => string | undefined): string {
  return XML_DECLARATION + serialize(root, inject);
}

/** Serialisation with attributes sorted and comments dropped, for comparing elements by content. */
export function canonical(node: XmlNode): string {
  if (node.kind === 'text') {
    return escapeText(node.text);
  }
  if (node.kind === 'raw') {
    return '';
  }
  const attrs = [...node.attrs].sort((a, b) => (a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0));
  return `<${node.name}${attrs.map(([n, v]) => ` ${n}="${escapeAttr(v)}"`).join('')}>${node.children.map(canonical).join('')}</${node.name}>`;
}

// ---------------------------------------------------------------------------------------------
// DOM helpers. Element lookups compare local names so prefixed main namespaces work too.
// ---------------------------------------------------------------------------------------------

export function localName(name: string): string {
  const colon = name.indexOf(':');
  return colon < 0 ? name : name.slice(colon + 1);
}

export function prefixOf(name: string): string {
  const colon = name.indexOf(':');
  return colon < 0 ? '' : name.slice(0, colon + 1);
}

export function elements(node: XmlElement): XmlElement[] {
  return node.children.filter((c): c is XmlElement => c.kind === 'element');
}

export function childrenNamed(node: XmlElement, local: string): XmlElement[] {
  return node.children.filter((c): c is XmlElement => c.kind === 'element' && localName(c.name) === local);
}

export function childNamed(node: XmlElement, local: string): XmlElement | undefined {
  return node.children.find((c): c is XmlElement => c.kind === 'element' && localName(c.name) === local);
}

/** All descendant elements (depth first, including `node`). */
export function descendants(node: XmlElement): XmlElement[] {
  const out: XmlElement[] = [node];
  for (let i = 0; i < out.length; i++) {
    for (const child of (out[i] as XmlElement).children) {
      if (child.kind === 'element') {
        out.push(child);
      }
    }
  }
  return out;
}

export function getAttr(node: XmlElement, name: string): string | undefined {
  return node.attrs.find((a) => a[0] === name)?.[1];
}

/** A numeric attribute, or `fallback` when it is missing or not a number. */
export function numberAttr(node: XmlElement, name: string, fallback = 0): number {
  const value = Number(getAttr(node, name));
  return Number.isFinite(value) && getAttr(node, name) !== undefined ? value : fallback;
}

/** Attribute by local name, ignoring its prefix (`r:id` matches `id` only when asked for `r:id`'s local part). */
export function getAttrLocal(node: XmlElement, local: string): string | undefined {
  return node.attrs.find((a) => localName(a[0]) === local)?.[1];
}

export function setAttr(node: XmlElement, name: string, value: string | undefined): void {
  const index = node.attrs.findIndex((a) => a[0] === name);
  if (value === undefined) {
    if (index >= 0) {
      node.attrs.splice(index, 1);
    }
  } else if (index >= 0) {
    (node.attrs[index] as [string, string])[1] = value;
  } else {
    node.attrs.push([name, value]);
  }
}

export function textOf(node: XmlElement): string {
  let out = '';
  for (const child of node.children) {
    if (child.kind === 'text') {
      out += child.text;
    } else if (child.kind === 'element') {
      out += textOf(child);
    }
  }
  return out;
}

export function setText(node: XmlElement, text: string): void {
  node.children = text === '' ? [] : [{ kind: 'text', text }];
}

export function element(name: string, attrs: [string, string][] = [], children: XmlNode[] = []): XmlElement {
  return { kind: 'element', name, attrs, children };
}

export function removeChild(parent: XmlElement, child: XmlElement): void {
  parent.children = parent.children.filter((c) => c !== child);
}

/** Deep copy. */
export function cloneElement(node: XmlElement): XmlElement {
  return {
    kind: 'element',
    name: node.name,
    attrs: node.attrs.map((a) => [a[0], a[1]]),
    children: node.children.map((c) => (c.kind === 'element' ? cloneElement(c) : c.kind === 'text' ? { kind: 'text', text: c.text } : c)),
  };
}
