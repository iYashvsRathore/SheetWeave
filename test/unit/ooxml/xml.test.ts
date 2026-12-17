import { describe, expect, it } from 'vitest';
import {
  canonical,
  childNamed,
  childrenNamed,
  cloneElement,
  decodeXml,
  descendants,
  element,
  escapeAttr,
  getAttr,
  getAttrLocal,
  localName,
  parseXml,
  parseXmlBytes,
  prefixOf,
  removeChild,
  serialize,
  serializeDocument,
  setAttr,
  setText,
  textOf,
} from '../../../src/ooxml/xml';

const errorCode = (fn: () => unknown): string => {
  try {
    fn();
  } catch (error: unknown) {
    return (error as { code?: string }).code ?? 'none';
  }
  return 'no error';
};

describe('parseXml', () => {
  it('parses elements, attributes, text, CDATA, comments and processing instructions', () => {
    const root = parseXml('\uFEFF<?xml version="1.0" encoding="UTF-8"?>\n<x:a xmlns:x="ns" b=\'1\' c="&lt;&amp;&#65;&#x42;&quot;&apos;&gt;"><!--c--><?pi data?><x:b>t<![CDATA[<raw>]]></x:b><e/></x:a>', 'p');
    expect(root.name).toBe('x:a');
    expect(getAttr(root, 'c')).toBe('<&AB"\'>');
    expect(textOf(childNamed(root, 'b') as never)).toBe('t<raw>');
    expect(serialize(root)).toBe('<x:a xmlns:x="ns" b="1" c="&lt;&amp;AB&quot;\'&gt;"><!--c--><?pi data?><x:b>t&lt;raw&gt;</x:b><e/></x:a>');
  });

  it('normalises whitespace in attribute values and keeps character references', () => {
    const root = parseXml('<a v="x\ty&#10;z"/>', 'p');
    expect(getAttr(root, 'v')).toBe('x y\nz');
    expect(serialize(root)).toBe('<a v="x y&#10;z"/>');
    expect(escapeAttr('\t\r')).toBe('&#9;&#13;');
  });

  it('never processes DOCTYPE or entity declarations', () => {
    expect(errorCode(() => parseXml('<!DOCTYPE a [<!ENTITY x "y">]><a>&x;</a>', 'p'))).toBe('EMR0206');
    expect(errorCode(() => parseXml('<!ENTITY x "y"><a/>', 'p'))).toBe('EMR0206');
    expect(errorCode(() => parseXml('<a>&custom;</a>', 'p'))).toBe('EMR0206');
  });

  it.each([
    ['<a><b></a>', 'mismatched'],
    ['<a>', 'end of document'],
    ['<a b="1" b="2"/>', 'duplicate'],
    ['text<a/>', 'outside'],
    ['<a/><b/>', 'root'],
    ['<a><![CDATA[x</a>', 'CDATA'],
    ['<a b=1/>', 'unquoted'],
    ['<?xml version="1.0" encoding="UTF-16"?><a/>', 'encoding'],
    ['<a/><?xml version="1.0"?>', 'declaration'],
    ['<a>&#1;</a>', 'character'],
    ['<a b="<"/>', 'contains'],
    ['<a>&amp</a>', 'unterminated entity'],
    ['<a b/>', 'value'],
    ['<a b="x/>', 'attribute'],
    ['<a/ >', 'empty-element'],
    ['<a></a', 'end tag'],
    ['<a><!-- x</a>', 'comment'],
    ['<a><?pi </a>', 'processing'],
    ['<a><!x></a>', 'declaration'],
    ['< a/>', 'name'],
    ['', 'end of document'],
  ])('rejects %s', (xml, detail) => {
    expect(() => parseXml(xml, 'part.xml')).toThrow(new RegExp(detail));
  });

  it('decodes UTF-8 strictly', () => {
    expect(decodeXml(new TextEncoder().encode('<a>é</a>'), 'p')).toBe('<a>é</a>');
    expect(errorCode(() => decodeXml(Uint8Array.of(0xff, 0xfe), 'p'))).toBe('EMR0207');
    expect(parseXmlBytes(new TextEncoder().encode('<a/>'), 'p').name).toBe('a');
  });
});

describe('DOM helpers', () => {
  it('finds, edits and copies elements', () => {
    const root = parseXml('<r xmlns:x="n"><x:item id="1" x:id="2">one</x:item><item>two</item>text</r>', 'p');
    expect(childrenNamed(root, 'item')).toHaveLength(2);
    expect(localName('x:item')).toBe('item');
    expect(prefixOf('x:item')).toBe('x:');
    expect(prefixOf('item')).toBe('');
    const first = childNamed(root, 'item') as never;
    expect(getAttrLocal(first, 'id')).toBe('1');
    setAttr(first, 'id', '3');
    setAttr(first, 'new', 'v');
    setAttr(first, 'x:id', undefined);
    setAttr(first, 'absent', undefined);
    expect(serialize(first)).toBe('<x:item id="3" new="v">one</x:item>');
    const copy = cloneElement(root);
    setText(childNamed(copy, 'item') as never, 'changed');
    expect(textOf(root)).toBe('onetwotext');
    expect(textOf(copy)).toBe('changedtwotext');
    setText(childNamed(copy, 'item') as never, '');
    removeChild(copy, childrenNamed(copy, 'item')[1] as never);
    expect(descendants(copy).map((e) => e.name)).toEqual(['r', 'x:item']);
    expect(canonical(element('a', [['z', '1'], ['b', '2']], [{ kind: 'raw', raw: '<!--x-->' }, { kind: 'text', text: '<' }]))).toBe('<a b="2" z="1">&lt;</a>');
    expect(serializeDocument(element('a'))).toBe('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<a/>');
    expect(serialize(root, (el) => (el.name === 'item' ? '<x/>' : undefined))).toContain('<x/>');
  });
});
