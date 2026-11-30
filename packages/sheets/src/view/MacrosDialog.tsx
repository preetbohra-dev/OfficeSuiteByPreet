import { Button, Dialog } from '@workdeck/ui';
import { useEffect, useState } from 'react';
import type { SheetController } from '../app/controller';
import { applyMacroOps, macroSnapshot, type SavedMacro } from '../macro/macro';
import { runMacro } from '../macro/run';
import type { MacroLibrary } from '../types';

const HELP = `// sheet.get("A1"), sheet.getFormula("A1"), sheet.set("A1", value or "=formula"),
// sheet.clear("A1:B2"), sheet.format("A1:B2", { bold: true, fill: "#FFFF00", numFmt: "0.00" }),
// sheet.selection, sheet.usedRange, workbook.sheets, log(...)
`;

/**
 * The macro library: write, record, run, save and delete macros. Macros run in an isolated
 * worker against a snapshot of the sheet; their changes apply as one undo step.
 */
export function MacrosDialog({
  ctrl,
  library,
  recorded,
  onClose,
}: {
  ctrl: SheetController;
  library: MacroLibrary;
  /** Code from the Macro Recorder, offered as a new macro. */
  recorded?: string;
  onClose(): void;
}) {
  const [macros, setMacros] = useState<SavedMacro[]>([]);
  const [current, setCurrent] = useState<SavedMacro>({
    id: '',
    name: recorded ? 'Recorded macro' : 'Macro1',
    code: recorded ?? HELP,
  });
  const [output, setOutput] = useState<string>();
  const [busy, setBusy] = useState(false);

  useEffect(() => {
    void library.list().then(setMacros);
  }, [library]);

  const save = async () => {
    const id = current.id || `m${Date.now()}`;
    const saved = { ...current, id, name: current.name.trim() || 'Macro' };
    setMacros(await library.save(saved));
    setCurrent(saved);
    setOutput(`Saved “${saved.name}”.`);
  };

  const run = async () => {
    setBusy(true);
    setOutput(undefined);
    const result = await runMacro(
      current.code,
      macroSnapshot(ctrl.doc, ctrl.sheet, ctrl.activeRange),
    );
    setBusy(false);
    const lines = [...result.log];
    if (result.error) lines.push(`Error: ${result.error}`);
    else {
      applyMacroOps(ctrl.doc, ctrl.sheet, result.ops);
      lines.push(`Done: ${result.ops.length} change${result.ops.length === 1 ? '' : 's'}.`);
    }
    setOutput(lines.join('\n'));
  };

  return (
    <Dialog
      open
      title="Macros"
      width={720}
      onClose={onClose}
      footer={<Button onClick={onClose}>Close</Button>}
    >
      <div className="ws-macros">
        <ul className="ws-macro-list" aria-label="Saved macros">
          {macros.map((m) => (
            <li key={m.id}>
              <button
                type="button"
                className={m.id === current.id ? 'is-selected' : undefined}
                onClick={() => {
                  setCurrent(m);
                  setOutput(undefined);
                }}
              >
                {m.name}
              </button>
            </li>
          ))}
          {!macros.length && <li className="ws-muted">No saved macros yet.</li>}
        </ul>
        <div className="wd-stack ws-macro-editor">
          <label>
            Name
            <input
              value={current.name}
              onChange={(e) => setCurrent({ ...current, name: e.target.value })}
            />
          </label>
          <textarea
            aria-label="Macro code"
            spellCheck={false}
            value={current.code}
            onChange={(e) => setCurrent({ ...current, code: e.target.value })}
          />
          <div className="ws-macro-actions">
            <Button variant="primary" disabled={busy} onClick={() => void run()}>
              Run
            </Button>
            <Button onClick={() => void save()}>Save</Button>
            <Button onClick={() => setCurrent({ id: '', name: 'Macro1', code: HELP })}>New</Button>
            {current.id && (
              <Button
                onClick={() =>
                  void library.remove(current.id).then((list) => {
                    setMacros(list);
                    setCurrent({ id: '', name: 'Macro1', code: HELP });
                  })
                }
              >
                Delete
              </Button>
            )}
          </div>
          {output && (
            <pre className="ws-macro-output" role="status">
              {output}
            </pre>
          )}
        </div>
      </div>
    </Dialog>
  );
}
