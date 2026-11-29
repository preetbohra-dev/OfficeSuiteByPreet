import { createHash } from 'node:crypto';
import { OoxmlError, readDocx, type DocxBlock } from '@workdeck/formats-ooxml';
import { readWorkbook, writeWorkbook } from '@workdeck/sheets/io';
import { exportPptx, importPptx, MediaStore } from '@workdeck/slides/io';
import { loadDocument, serializeDocument } from '@workdeck/writer/io';

/**
 * What happened to one corpus file:
 * - `ok`: opened, saved without edits, and the reopened content matches
 * - `rejected`: refused with a clear error (encrypted, legacy or not an Office file)
 * - `changed`: opened and saved, but the content differs after reopening
 * - `crash`: an unexpected exception
 */
export type Outcome = 'ok' | 'rejected' | 'changed' | 'crash';

export interface Result {
  outcome: Outcome;
  detail?: string;
}

/** Blocks without where they came from, for comparing content. */
function content(blocks: DocxBlock[]): string {
  return JSON.stringify(blocks, (key, value: unknown) => (key === 'source' ? undefined : value));
}

function checkDocx(name: string, bytes: Uint8Array): Result {
  const loaded = loadDocument(name, bytes);
  const saved = serializeDocument(loaded.doc, 'docx', loaded.coreProperties, loaded.original);
  return content(readDocx(saved).blocks) === content(readDocx(bytes).blocks)
    ? { outcome: 'ok' }
    : { outcome: 'changed', detail: 'body blocks differ after save' };
}

/** A hash of every sheet name and cell input; a running hash because cells can be huge. */
function sheetsContent(bytes: Uint8Array): string {
  const doc = readWorkbook(bytes);
  const hash = createHash('sha256');
  for (const sheet of doc.sheets) {
    hash.update(`sheet:${sheet.name}|`);
    const used = doc.usedRange(sheet);
    if (!used) continue;
    for (let r = used.top; r <= used.bottom; r++) {
      for (let c = used.left; c <= used.right; c++) {
        const input = doc.getInput(sheet, r, c);
        if (input !== null) hash.update(`${r},${c}:${JSON.stringify(input)}|`);
      }
    }
  }
  return hash.digest('hex');
}

function checkXlsx(bytes: Uint8Array): Result {
  const before = sheetsContent(bytes);
  const after = sheetsContent(writeWorkbook(readWorkbook(bytes)));
  return before === after
    ? { outcome: 'ok' }
    : { outcome: 'changed', detail: 'cell inputs differ after save' };
}

/** Slide count and every text string, in order. */
function slidesContent(bytes: Uint8Array): string {
  const deck = importPptx(bytes, new MediaStore());
  const texts: string[] = [];
  JSON.stringify(deck, (key, value: unknown) => {
    // Empty runs carry no text and saving drops them, so they don't count.
    if (key === 'text' && typeof value === 'string' && value) texts.push(value);
    return value;
  });
  return JSON.stringify({ slides: deck.slides.length, texts });
}

function checkPptx(bytes: Uint8Array): Result {
  const media = new MediaStore();
  const before = slidesContent(bytes);
  const after = slidesContent(exportPptx(importPptx(bytes, media), media));
  return before === after
    ? { outcome: 'ok' }
    : { outcome: 'changed', detail: 'slides or text differ after save' };
}

/** Opens, saves and reopens one file with the same code the apps use. */
export function checkFile(name: string, bytes: Uint8Array): Result {
  try {
    if (name.endsWith('.docx')) return checkDocx(name, bytes);
    if (name.endsWith('.xlsx')) return checkXlsx(bytes);
    if (name.endsWith('.pptx')) return checkPptx(bytes);
    return { outcome: 'rejected', detail: 'not a corpus format' };
  } catch (e) {
    // The format library refuses encrypted, legacy and non-Office files on purpose.
    if (e instanceof OoxmlError) return { outcome: 'rejected', detail: e.code };
    const message = e instanceof Error ? `${e.name}: ${e.message}` : String(e);
    return { outcome: 'crash', detail: message.slice(0, 200) };
  }
}
