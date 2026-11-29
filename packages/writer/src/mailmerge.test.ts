import { readDocx, writeXlsx, type DocxParagraph } from '@workdeck/formats-ooxml';
import type { Mark } from 'prosemirror-model';
import { EditorState, TextSelection } from 'prosemirror-state';
import { describe, expect, it } from 'vitest';
import { docToDocx, docxToDoc } from './io/docx';
import {
  insertMergeField,
  mergeDocument,
  mergeFieldNames,
  mergePreviewKey,
  mergePreviewPlugin,
  parseMergeData,
} from './mailmerge';
import { schema } from './schema';
import { doc, p } from './test-utils';

const field = (name: string, marks: readonly Mark[] = []) =>
  schema.nodes.merge_field!.create({ name }, null, marks);
const enc = (s: string) => new TextEncoder().encode(s);

describe('recipient lists', () => {
  it('reads CSV with quotes, commas, line breaks and blank lines', () => {
    const data = parseMergeData(
      'people.csv',
      enc('Name,City,Note\r\n"Lee, Ada",Oslo,"says ""hi""\ntwice"\r\n\r\nBo,Rome,\n'),
    );
    expect(data.fields).toEqual(['Name', 'City', 'Note']);
    expect(data.records).toEqual([
      { Name: 'Lee, Ada', City: 'Oslo', Note: 'says "hi"\ntwice' },
      { Name: 'Bo', City: 'Rome', Note: '' },
    ]);
  });

  it('guesses tab and semicolon delimiters and reads the first sheet of a workbook', () => {
    expect(parseMergeData('a.tsv', enc('A\tB\n1\t2')).records).toEqual([{ A: '1', B: '2' }]);
    expect(parseMergeData('a.csv', enc('A;B\n1;2')).records).toEqual([{ A: '1', B: '2' }]);
    const xlsx = writeXlsx({
      sheets: [{ name: 'S', rows: [['Name', 'Amount'], ['Ada', 42], ['Bo']] }],
    });
    expect(parseMergeData('list.xlsx', xlsx)).toEqual({
      fields: ['Name', 'Amount'],
      records: [
        { Name: 'Ada', Amount: '42' },
        { Name: 'Bo', Amount: '' },
      ],
    });
  });

  it('refuses a list without a header row', () => {
    expect(() => parseMergeData('empty.csv', enc('\n\n'))).toThrow(/header row/);
    expect(parseMergeData('blank-name.csv', enc('A,\n1,2')).fields).toEqual(['A', 'Column2']);
  });
});

describe('merging', () => {
  const letter = doc(
    p('Dear ', field('Name', [schema.marks.bold!.create()]), ','),
    p('See you in ', field('City'), '.'),
  );

  it('fills one copy per record, keeping formatting and dropping empty fields', () => {
    const merged = mergeDocument(letter, {
      fields: ['Name', 'City'],
      records: [
        { Name: 'Ada', City: 'Oslo' },
        { Name: 'Bo', City: '' },
      ],
    });
    expect(merged.childCount).toBe(5);
    expect(merged.child(0).textContent).toBe('Dear Ada,');
    expect(
      merged
        .child(0)
        .child(1)
        .marks.map((m) => m.type.name),
    ).toEqual(['bold']);
    expect(merged.child(2).type.name).toBe('page_break');
    expect(merged.child(4).textContent).toBe('See you in .');
    expect(mergeDocument(letter, { fields: [], records: [] }).textContent).toBe('');
  });

  it('lists the fields a document uses and inserts new ones at the cursor', () => {
    expect(mergeFieldNames(letter)).toEqual(['Name', 'City']);
    let state = EditorState.create({ doc: doc(p('Hi ')), plugins: [mergePreviewPlugin()] });
    state = state.apply(state.tr.setSelection(TextSelection.create(state.doc, 4)));
    insertMergeField('First Name')(state, (tr) => (state = state.apply(tr)));
    expect(mergeFieldNames(state.doc)).toEqual(['First Name']);
    state = state.apply(state.tr.setMeta(mergePreviewKey, { 'First Name': 'Ada' }));
    expect(mergePreviewKey.getState(state)).toEqual({ 'First Name': 'Ada' });
  });

  it('saves fields as Word MERGEFIELDs and reads simple and complex ones back', () => {
    const bytes = docToDocx(letter);
    const runs = (readDocx(bytes).blocks[0] as DocxParagraph).runs;
    expect(runs.map((r) => r.content)).toContainEqual([{ type: 'mergeField', name: 'Name' }]);
    expect(mergeFieldNames(docxToDoc(bytes).doc)).toEqual(['Name', 'City']);
    expect(new TextDecoder().decode(bytes)).not.toContain('MERGEFIELD'); // the part is deflated
  });
});
