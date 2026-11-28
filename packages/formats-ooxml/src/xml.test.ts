import { describe, expect, it } from 'vitest';
import { XmlParseError } from './errors';
import {
  decodeXmlBytes,
  el,
  findChild,
  getAttribute,
  getAttributeNS,
  isElement,
  parseXml,
  serializeXml,
  textContent,
  XML_NS,
  type XmlElement,
} from './xml';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';

const TRICKY = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r
<?mso-application progid="Word.Document"?>
<!-- leading comment -->
<w:document xmlns:w="${W}" xmlns:mc="${MC}" xmlns:w14="${W14}" mc:Ignorable="w14 wp14" w14:unknownAttr="keep &amp; me">
  <w:body>
    <w:p w14:paraId="1A2B3C4D">
      <w:r><w:t xml:space="preserve">  leading and trailing  </w:t></w:r>
      <w:r><w:t>&lt;tag&gt; &amp; &quot;q&quot; &apos;a&apos; &#169; &#x1F600;</w:t></w:r>
      <mc:AlternateContent>
        <mc:Choice Requires="w14"><w14:fancy w14:val="x"/></mc:Choice>
        <mc:Fallback><w:r><w:t>fallback</w:t></w:r></mc:Fallback>
      </mc:AlternateContent>
      <x:foreign xmlns:x="urn:example:unknown" x:a='single "quoted"'><x:deep/></x:foreign>
      <w:r><w:instrText><![CDATA[ HYPERLINK "a<b" ]]></w:instrText></w:r>
      <?custom-pi some data?>
    </w:p>
  </w:body>
</w:document>
<!-- trailing comment -->`;

describe('parseXml', () => {
  it('resolves namespaces for elements and attributes', () => {
    const doc = parseXml(TRICKY);
    expect(doc.root.namespace).toBe(W);
    expect(getAttributeNS(doc.root, MC, 'Ignorable')).toBe('w14 wp14');
    expect(getAttributeNS(doc.root, W14, 'unknownAttr')).toBe('keep & me');
    const body = findChild(doc.root, W, 'body')!;
    const p = findChild(body, W, 'p')!;
    const alt = findChild(p, MC, 'AlternateContent')!;
    const choice = findChild(alt, MC, 'Choice')!;
    expect(isElement(choice.children[0], W14, 'fancy')).toBe(true);
    const foreign = findChild(p, 'urn:example:unknown', 'foreign')!;
    expect(getAttributeNS(foreign, 'urn:example:unknown', 'a')).toBe('single "quoted"');
    expect(foreign.children[0]).toMatchObject({ name: 'x:deep', namespace: 'urn:example:unknown' });
  });

  it('decodes entities and character references, keeps CDATA and xml:space', () => {
    const doc = parseXml(TRICKY);
    const p = findChild(findChild(doc.root, W, 'body')!, W, 'p')!;
    const runs = p.children.filter((c): c is XmlElement => isElement(c, W, 'r'));
    const t1 = findChild(runs[0]!, W, 't')!;
    expect(getAttributeNS(t1, XML_NS, 'space')).toBe('preserve');
    expect(textContent(t1)).toBe('  leading and trailing  ');
    expect(textContent(runs[1]!)).toBe('<tag> & "q" \'a\' © \u{1F600}');
    const instr = findChild(runs[2]!, W, 'instrText')!;
    expect(instr.children[0]).toEqual({ type: 'cdata', value: ' HYPERLINK "a<b" ' });
  });

  it('keeps declaration, processing instructions and comments', () => {
    const doc = parseXml(TRICKY);
    expect(doc.declaration).toEqual({ version: '1.0', encoding: 'UTF-8', standalone: 'yes' });
    expect(doc.before).toEqual([
      { type: 'pi', target: 'mso-application', data: 'progid="Word.Document"' },
      { type: 'comment', value: ' leading comment ' },
    ]);
    expect(doc.after).toEqual([{ type: 'comment', value: ' trailing comment ' }]);
  });

  it('round-trips tricky XML to an equivalent tree', () => {
    const first = parseXml(TRICKY);
    const text = serializeXml(first);
    const second = parseXml(text);
    expect(second).toEqual(first);
    // Serialization is stable.
    expect(serializeXml(second)).toBe(text);
    expect(text).toContain('mc:Ignorable="w14 wp14"');
    expect(text).toContain('xmlns:x="urn:example:unknown"');
    expect(text).toContain('<w:t xml:space="preserve">  leading and trailing  </w:t>');
    expect(text).toContain('<![CDATA[ HYPERLINK "a<b" ]]>');
    expect(text).toContain('<?custom-pi some data?>');
  });

  it('normalizes attribute whitespace and line endings per the XML spec', () => {
    const doc = parseXml('<a b="x\ty\r\nz" c="1&#10;2">l1\r\nl2\rl3</a>');
    expect(getAttribute(doc.root, 'b')).toBe('x y z');
    expect(getAttribute(doc.root, 'c')).toBe('1\n2');
    expect(textContent(doc.root)).toBe('l1\nl2\nl3');
    expect(parseXml(serializeXml(doc))).toEqual(doc);
  });

  it('decodes UTF-8 with BOM, UTF-16 LE/BE with BOM and declared encodings', () => {
    const xml = '<?xml version="1.0" encoding="UTF-16"?><r a="é">日本 ✓</r>';
    const utf16le = new Uint8Array(2 + xml.length * 2);
    const utf16be = new Uint8Array(2 + xml.length * 2);
    utf16le.set([0xff, 0xfe]);
    utf16be.set([0xfe, 0xff]);
    for (let i = 0; i < xml.length; i++) {
      const c = xml.charCodeAt(i);
      utf16le[2 + i * 2] = c & 0xff;
      utf16le[3 + i * 2] = c >> 8;
      utf16be[2 + i * 2] = c >> 8;
      utf16be[3 + i * 2] = c & 0xff;
    }
    const utf8bom = new Uint8Array([0xef, 0xbb, 0xbf, ...new TextEncoder().encode(xml)]);
    for (const bytes of [utf16le, utf16be, utf8bom]) {
      const doc = parseXml(bytes);
      expect(textContent(doc.root)).toBe('日本 ✓');
      expect(getAttribute(doc.root, 'a')).toBe('é');
    }
    const latin1 = new Uint8Array([
      ...new TextEncoder().encode('<?xml version="1.0" encoding="ISO-8859-1"?><r>'),
      0xe9,
      ...new TextEncoder().encode('</r>'),
    ]);
    expect(decodeXmlBytes(latin1)).toContain('<r>é</r>');
  });

  it('keeps a DOCTYPE verbatim without expanding its entities', () => {
    const doc = parseXml('<!DOCTYPE r [<!ENTITY x "boom">]><r>ok</r>');
    expect(doc.before[0]).toEqual({ type: 'doctype', value: 'DOCTYPE r [<!ENTITY x "boom">]' });
    expect(() => parseXml('<!DOCTYPE r [<!ENTITY x "boom">]><r>&x;</r>')).toThrow(XmlParseError);
  });

  it('rejects malformed XML with a typed error', () => {
    for (const bad of ['<a><b></a>', '<a', '<a b=c/>', '<a>&bogus;</a>', '', '<a/><b/>', 'x<a/>']) {
      expect(() => parseXml(bad), bad).toThrow(XmlParseError);
    }
  });
});

describe('serializeXml', () => {
  it('escapes text and attributes', () => {
    const node = el('a', { v: 'x"<&>\n\t' }, 'a < b & c > d\r');
    expect(serializeXml(node)).toBe(
      '<a v="x&quot;&lt;&amp;&gt;&#10;&#9;">a &lt; b &amp; c &gt; d&#13;</a>',
    );
    expect(textContent(parseXml(serializeXml(node)).root)).toBe('a < b & c > d\r');
  });

  it('drops characters XML 1.0 cannot represent and splits "]]>" in CDATA', () => {
    expect(serializeXml(el('a', {}, 'x\u0001y\u000bz'))).toBe('<a>xyz</a>');
    const cdata = serializeXml({
      type: 'element',
      name: 'a',
      attributes: [],
      children: [{ type: 'cdata', value: 'a]]>b' }],
    });
    expect(textContent(parseXml(cdata).root)).toBe('a]]>b');
  });

  it('builds elements with el(), skipping undefined attributes and falsy children', () => {
    const node = el('p', { a: 1, b: undefined, c: true }, null, false, ['x', el('br')], undefined);
    expect(serializeXml(node)).toBe('<p a="1" c="true">x<br/></p>');
  });
});
