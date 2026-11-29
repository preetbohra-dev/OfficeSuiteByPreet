import type {
  CoreProperties,
  DocxBlock,
  DocxDocument,
  DocxParagraph,
  DocxRun,
  DocxTable,
  ParagraphProperties,
  RunProperties,
} from '@workdeck/formats-ooxml';

/*
 * A reader for Rich Text Format: text with character and paragraph formatting, fonts,
 * colours, lists and simple tables, into the docx model Writer opens. Pictures, fields'
 * instructions, headers and footers are skipped (field results are kept).
 */

interface CharState {
  props: RunProperties;
  /** Characters to skip after a \u escape (\ucN). */
  uc: number;
}

interface ParaState {
  props: ParagraphProperties;
  inTable: boolean;
  list?: number;
  level: number;
}

const twips = (n: number) => n / 20;

/** Destinations whose text is not document text. */
const SKIP = new Set([
  'fonttbl',
  'colortbl',
  'stylesheet',
  'info',
  'pict',
  'object',
  'header',
  'headerl',
  'headerr',
  'headerf',
  'footer',
  'footerl',
  'footerr',
  'footerf',
  'fldinst',
  'listtable',
  'listoverridetable',
  'pntext',
  'pntxta',
  'pntxtb',
  'themedata',
  'colorschememapping',
  'latentstyles',
  'datastore',
  'xmlnstbl',
  'rsidtbl',
  'generator',
  'filetbl',
  'revtbl',
  'listtext',
  'bkmkstart',
  'bkmkend',
]);

type Token =
  | { kind: 'open' }
  | { kind: 'close' }
  | { kind: 'word'; word: string; param?: number }
  | { kind: 'symbol'; char: string }
  | { kind: 'hex'; byte: number }
  | { kind: 'text'; text: string };

function* tokenize(src: string): Generator<Token> {
  let i = 0;
  while (i < src.length) {
    const ch = src[i]!;
    if (ch === '{') {
      yield { kind: 'open' };
      i++;
    } else if (ch === '}') {
      yield { kind: 'close' };
      i++;
    } else if (ch === '\\') {
      const next = src[i + 1] ?? '';
      if (/[a-zA-Z]/.test(next)) {
        const m = /^([a-zA-Z]+)(-?\d+)? ?/.exec(src.slice(i + 1, i + 40))!;
        yield m[2] !== undefined
          ? { kind: 'word', word: m[1]!, param: Number(m[2]) }
          : { kind: 'word', word: m[1]! };
        i += 1 + m[0].length;
      } else if (next === "'") {
        yield { kind: 'hex', byte: parseInt(src.slice(i + 2, i + 4), 16) || 0 };
        i += 4;
      } else {
        yield { kind: 'symbol', char: next };
        i += 2;
      }
    } else if (ch === '\r' || ch === '\n') {
      i++;
    } else {
      let j = i;
      while (j < src.length && !'{}\\\r\n'.includes(src[j]!)) j++;
      yield { kind: 'text', text: src.slice(i, j) };
      i = j;
    }
  }
}

function decoder(codepage: number): TextDecoder {
  try {
    return new TextDecoder(`windows-${codepage}`);
  } catch {
    return new TextDecoder('windows-1252');
  }
}

/** Parses RTF text into the docx model. Throws when the text does not start like RTF. */
export function readRtf(text: string): DocxDocument {
  if (!text.trimStart().startsWith('{\\rtf')) throw new Error('This is not an RTF file.');
  const fonts = new Map<number, string>();
  const colors: (string | undefined)[] = [];
  const core: CoreProperties = {};
  const blocks: DocxBlock[] = [];
  let decode = decoder(1252);
  let bytes: number[] = [];

  let char: CharState = { props: {}, uc: 1 };
  let para: ParaState = { props: {}, inTable: false, level: 0 };
  const stack: { char: CharState; para: ParaState; dest?: string; skip: boolean }[] = [];
  let skip = false;
  let dest: string | undefined;
  /** First control word of the current group, to recognise destinations. */
  let groupStart = false;
  let ignorable = false;
  let skipChars = 0;

  let runs: DocxRun[] = [];
  let table: DocxTable | undefined;
  let row: DocxTable['rows'][number] | undefined;
  let cell: DocxBlock[] | undefined;
  let fontEntry: { id: number; name: string } | undefined;
  let color = { r: 0, g: 0, b: 0, set: false };
  let infoText = '';

  const flushBytes = () => {
    if (!bytes.length) return;
    const text = decode.decode(new Uint8Array(bytes));
    bytes = [];
    addText(text);
  };
  const addText = (text: string) => {
    if (!text) return;
    if (skip) {
      if (dest === 'fonttbl' && fontEntry) fontEntry.name += text;
      if (dest === 'title' || dest === 'author' || dest === 'subject') infoText += text;
      return;
    }
    const last = runs.at(-1);
    if (
      last &&
      JSON.stringify(last.properties) === JSON.stringify(char.props) &&
      last.content.at(-1)?.type === 'text'
    ) {
      const c = last.content.at(-1) as { type: 'text'; text: string };
      c.text += text;
    } else {
      runs.push({ properties: { ...char.props }, content: [{ type: 'text', text }] });
    }
  };
  const addContent = (content: DocxRun['content'][number]) => {
    flushBytes();
    if (skip) return;
    runs.push({ properties: { ...char.props }, content: [content] });
  };
  const endParagraph = () => {
    flushBytes();
    const p: DocxParagraph = { type: 'paragraph', runs };
    if (Object.keys(para.props).length) p.properties = { ...para.props };
    if (para.list !== undefined)
      p.numbering = { numId: para.list, level: para.level, format: 'bullet' };
    runs = [];
    if (para.inTable) {
      (cell ??= []).push(p);
    } else {
      closeTable();
      blocks.push(p);
    }
  };
  const closeTable = () => {
    if (!table) return;
    if (row?.cells.length) table.rows.push(row);
    if (table.rows.length) blocks.push(table);
    table = undefined;
    row = undefined;
  };

  for (const t of tokenize(text)) {
    if (t.kind !== 'hex') flushBytes();
    if (t.kind === 'open') {
      stack.push({ char: { ...char, props: { ...char.props } }, para, dest, skip });
      groupStart = true;
      ignorable = false;
      continue;
    }
    if (t.kind === 'close') {
      if (dest === 'fonttbl' && fontEntry) {
        fonts.set(fontEntry.id, fontEntry.name.replace(/;\s*$/, '').trim());
        fontEntry = undefined;
      }
      if (dest && ['title', 'author', 'subject'].includes(dest)) {
        const key = dest === 'author' ? 'creator' : (dest as 'title' | 'subject');
        core[key] = infoText.trim();
        infoText = '';
      }
      const saved = stack.pop();
      if (saved) {
        char = saved.char;
        // Paragraph properties persist past groups, as in Word.
        dest = saved.dest;
        skip = saved.skip;
      }
      groupStart = false;
      continue;
    }
    const wasStart: boolean = groupStart;
    groupStart = false;
    if (t.kind === 'symbol') {
      if (t.char === '*') {
        ignorable = true;
        groupStart = wasStart;
        continue;
      }
      if (skipChars > 0) {
        skipChars--;
        continue;
      }
      if (t.char === '~') addText(' ');
      else if (t.char === '_') addText('‑');
      else if (t.char === '-') continue;
      else if (t.char === '\\' || t.char === '{' || t.char === '}') addText(t.char);
      continue;
    }
    if (t.kind === 'hex') {
      if (skipChars > 0) {
        skipChars--;
        continue;
      }
      bytes.push(t.byte);
      continue;
    }
    if (t.kind === 'text') {
      let s = t.text;
      if (skipChars > 0) {
        const n = Math.min(skipChars, s.length);
        s = s.slice(n);
        skipChars -= n;
      }
      if (dest === 'colortbl' && s.includes(';')) {
        for (let k = 0; k < s.split(';').length - 1; k++) {
          colors.push(
            color.set
              ? [color.r, color.g, color.b]
                  .map((v) => v.toString(16).padStart(2, '0'))
                  .join('')
                  .toUpperCase()
              : undefined,
          );
          color = { r: 0, g: 0, b: 0, set: false };
        }
        continue;
      }
      addText(s);
      continue;
    }
    // Control words.
    const { word, param } = t;
    if (
      wasStart &&
      (ignorable || SKIP.has(word) || ['title', 'author', 'subject'].includes(word))
    ) {
      dest = word;
      skip = true;
      if (word === 'fonttbl' || word === 'colortbl') dest = word;
      continue;
    }
    if (wasStart && word === 'fldrslt') continue;
    if (dest === 'fonttbl') {
      if (word === 'f' && param !== undefined) {
        // Font tables may list fonts without a group each: finish the previous one.
        if (fontEntry) fonts.set(fontEntry.id, fontEntry.name.replace(/;\s*$/, '').trim());
        fontEntry = { id: param, name: '' };
      }
      continue;
    }
    if (dest === 'colortbl') {
      if (word === 'red') color = { ...color, r: param ?? 0, set: true };
      else if (word === 'green') color = { ...color, g: param ?? 0, set: true };
      else if (word === 'blue') color = { ...color, b: param ?? 0, set: true };
      continue;
    }
    if (skip) continue;
    const on = param === undefined || param !== 0;
    const set = <K extends keyof RunProperties>(k: K, v: RunProperties[K] | undefined) => {
      char.props = { ...char.props };
      if (v === undefined || v === false) delete char.props[k];
      else char.props[k] = v;
    };
    switch (word) {
      case 'ansicpg':
        decode = decoder(param ?? 1252);
        break;
      case 'uc':
        char.uc = param ?? 1;
        break;
      case 'u':
        addText(String.fromCharCode(((param ?? 0) + 65536) % 65536));
        skipChars = char.uc;
        break;
      case 'par':
        endParagraph();
        break;
      case 'line':
        addContent({ type: 'break', kind: 'line' });
        break;
      case 'page':
        addContent({ type: 'break', kind: 'page' });
        break;
      case 'tab':
        addContent({ type: 'tab' });
        break;
      case 'emdash':
        addText('—');
        break;
      case 'endash':
        addText('–');
        break;
      case 'bullet':
        addText('•');
        break;
      case 'lquote':
        addText('‘');
        break;
      case 'rquote':
        addText('’');
        break;
      case 'ldblquote':
        addText('“');
        break;
      case 'rdblquote':
        addText('”');
        break;
      case 'plain':
        char.props = {};
        break;
      case 'b':
        set('bold', on);
        break;
      case 'i':
        set('italic', on);
        break;
      case 'strike':
        set('strike', on);
        break;
      case 'ul':
        set('underline', on ? 'single' : undefined);
        break;
      case 'uldb':
        set('underline', on ? 'double' : undefined);
        break;
      case 'ulnone':
        set('underline', undefined);
        break;
      case 'super':
        set('vertAlign', 'superscript');
        break;
      case 'sub':
        set('vertAlign', 'subscript');
        break;
      case 'nosupersub':
        set('vertAlign', undefined);
        break;
      case 'fs':
        set('fontSize', param ? param / 2 : undefined);
        break;
      case 'f':
        set('font', fonts.get(param ?? -1));
        break;
      case 'cf':
        set('color', param ? colors[param] : undefined);
        break;
      case 'highlight':
      case 'cb':
        set('shading', param ? colors[param] : undefined);
        break;
      case 'pard':
        para = { props: {}, inTable: false, level: 0 };
        break;
      case 'ql':
        para = { ...para, props: { ...para.props, align: 'left' } };
        break;
      case 'qc':
        para = { ...para, props: { ...para.props, align: 'center' } };
        break;
      case 'qr':
        para = { ...para, props: { ...para.props, align: 'right' } };
        break;
      case 'qj':
        para = { ...para, props: { ...para.props, align: 'justify' } };
        break;
      case 'li':
        para = { ...para, props: { ...para.props, indentLeft: twips(param ?? 0) } };
        break;
      case 'ri':
        para = { ...para, props: { ...para.props, indentRight: twips(param ?? 0) } };
        break;
      case 'fi': {
        const props = { ...para.props };
        delete props.firstLine;
        delete props.hanging;
        if ((param ?? 0) > 0) props.firstLine = twips(param!);
        else if ((param ?? 0) < 0) props.hanging = twips(-param!);
        para = { ...para, props };
        break;
      }
      case 'sb':
        para = { ...para, props: { ...para.props, spaceBefore: twips(param ?? 0) } };
        break;
      case 'sa':
        para = { ...para, props: { ...para.props, spaceAfter: twips(param ?? 0) } };
        break;
      case 'ls':
        para = { ...para, list: param ?? 1 };
        break;
      case 'ilvl':
        para = { ...para, level: param ?? 0 };
        break;
      case 'intbl':
        para = { ...para, inTable: true };
        break;
      case 'trowd':
        if (!table) table = { type: 'table', rows: [] };
        row = { cells: [] };
        break;
      case 'cell':
        if (runs.length || !cell) endParagraph();
        if (!table) table = { type: 'table', rows: [] };
        (row ??= { cells: [] }).cells.push({ blocks: cell ?? [{ type: 'paragraph', runs: [] }] });
        cell = undefined;
        break;
      case 'row':
        if (table && row?.cells.length) table.rows.push(row);
        row = undefined;
        break;
    }
  }
  flushBytes();
  if (runs.length) endParagraph();
  closeTable();
  return {
    blocks: blocks.length ? blocks : [{ type: 'paragraph', runs: [] }],
    coreProperties: core,
  };
}
