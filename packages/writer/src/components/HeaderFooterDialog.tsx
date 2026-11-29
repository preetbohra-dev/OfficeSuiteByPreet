import { Button, Dialog, Select } from '@workdeck/ui';
import { useEffect, useRef, useState } from 'react';
import type { HeaderFooter } from '../schema';

type Kind = 'header' | 'footer';
type Align = NonNullable<HeaderFooter['align']>;

export interface HeaderFooterDialogProps {
  /** Which box gets focus; `pageNumber` focuses the footer and offers a page number. */
  open: Kind | 'pageNumber' | null;
  header: HeaderFooter | null;
  footer: HeaderFooter | null;
  onApply(header: HeaderFooter | null, footer: HeaderFooter | null): void;
  onClose(): void;
}

const ALIGNS = [
  { value: 'left', label: 'Left' },
  { value: 'center', label: 'Center' },
  { value: 'right', label: 'Right' },
];

/** Edits the page header and footer as text; {PAGE} and {NUMPAGES} become page numbers. */
export function HeaderFooterDialog({
  open,
  header,
  footer,
  onApply,
  onClose,
}: HeaderFooterDialogProps) {
  const [text, setText] = useState<Record<Kind, string>>({ header: '', footer: '' });
  const [align, setAlign] = useState<Record<Kind, Align>>({ header: 'left', footer: 'center' });
  const boxes = {
    header: useRef<HTMLTextAreaElement>(null),
    footer: useRef<HTMLTextAreaElement>(null),
  };

  useEffect(() => {
    if (!open) return;
    const footerText =
      open === 'pageNumber' && !footer?.text ? 'Page {PAGE} of {NUMPAGES}' : (footer?.text ?? '');
    setText({ header: header?.text ?? '', footer: footerText });
    setAlign({ header: header?.align ?? 'left', footer: footer?.align ?? 'center' });
  }, [open, header, footer]);

  const insert = (kind: Kind, token: string) => {
    const box = boxes[kind].current;
    const at = box?.selectionStart ?? text[kind].length;
    setText((t) => ({ ...t, [kind]: t[kind].slice(0, at) + token + t[kind].slice(at) }));
    box?.focus();
  };

  const value = (kind: Kind): HeaderFooter | null => {
    const before = kind === 'header' ? header : footer;
    // Unchanged: hand back the original, so a header with pictures isn't rewritten as text.
    if (before && text[kind] === before.text && align[kind] === (before.align ?? 'left')) {
      return before;
    }
    if (!text[kind]) return null;
    return { text: text[kind], ...(align[kind] !== 'left' ? { align: align[kind] } : {}) };
  };
  const replacesComplex = (kind: Kind, before: HeaderFooter | null) =>
    before?.complex && text[kind] !== before.text;

  return (
    <Dialog
      open={!!open}
      title="Header & Footer"
      onClose={onClose}
      onOk={() => onApply(value('header'), value('footer'))}
      initialFocus={open === 'header' ? boxes.header : boxes.footer}
      width={460}
    >
      {(['header', 'footer'] as const).map((kind) => (
        <fieldset key={kind} className="wd-writer-hf-field">
          <legend>{kind === 'header' ? 'Header' : 'Footer'}</legend>
          <textarea
            ref={boxes[kind]}
            aria-label={kind === 'header' ? 'Header text' : 'Footer text'}
            rows={2}
            value={text[kind]}
            onChange={(e) => setText((t) => ({ ...t, [kind]: e.target.value }))}
          />
          <div className="wd-writer-hf-row">
            <Select
              label="Alignment"
              value={align[kind]}
              options={ALIGNS}
              onChange={(v) => setAlign((a) => ({ ...a, [kind]: v as Align }))}
            />
            <Button onClick={() => insert(kind, '{PAGE}')}>Page number</Button>
            <Button onClick={() => insert(kind, '{NUMPAGES}')}>Page count</Button>
          </div>
          {replacesComplex(kind, kind === 'header' ? header : footer) && (
            <p className="wd-writer-hf-note" role="note">
              This {kind} has pictures, tables or fields Writer can&apos;t edit yet. Changing it
              replaces them with this text.
            </p>
          )}
        </fieldset>
      ))}
    </Dialog>
  );
}
