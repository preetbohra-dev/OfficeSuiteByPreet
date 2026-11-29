import { ColorPalette, Menu, type MenuItemDef } from '@workdeck/ui';
import { useRef, useState } from 'react';
import type { SheetController } from '../app/controller';

export interface SheetTabsProps {
  ctrl: SheetController;
  onError(message: string): void;
  onConfirm(message: string, ok: () => void): void;
}

/** Sheet tabs: switch, add, rename (double-click), delete, reorder (drag) and colour. */
export function SheetTabs({ ctrl, onError, onConfirm }: SheetTabsProps) {
  const { doc } = ctrl;
  const [renaming, setRenaming] = useState<number>();
  const [draft, setDraft] = useState('');
  const [menu, setMenu] = useState<{ id: number; anchor: HTMLElement }>();
  const [colorFor, setColorFor] = useState<{ id: number; anchor: HTMLElement }>();
  const dragFrom = useRef<number | undefined>(undefined);

  const startRename = (id: number) => {
    const s = doc.sheetById(id);
    if (!s) return;
    setDraft(s.name);
    setRenaming(id);
  };
  const finishRename = () => {
    const s = renaming !== undefined ? doc.sheetById(renaming) : undefined;
    setRenaming(undefined);
    if (!s || draft === s.name) return;
    const err = doc.renameSheet(s, draft.trim());
    if (err) onError(err);
  };

  const menuItems = (id: number): MenuItemDef[] => {
    const index = doc.sheets.findIndex((s) => s.id === id);
    return [
      {
        id: 'insert',
        label: 'Insert',
        onSelect: () => ctrl.setSheet(doc.addSheet(undefined, index + 1).id),
      },
      {
        id: 'delete',
        label: 'Delete',
        disabled: doc.sheets.length <= 1,
        onSelect: () => {
          const s = doc.sheetById(id);
          if (!s) return;
          const remove = () => {
            doc.deleteSheet(s);
            ctrl.setSheet(doc.sheets[Math.max(0, index - 1)]!.id);
          };
          if (s.cells.size)
            onConfirm(`Sheet "${s.name}" will be permanently deleted. Continue?`, remove);
          else remove();
        },
      },
      { id: 'rename', label: 'Rename', onSelect: () => startRename(id) },
      {
        id: 'copy',
        label: 'Duplicate',
        onSelect: () => {
          const s = doc.sheetById(id);
          if (s) ctrl.setSheet(doc.duplicateSheet(s).id);
        },
      },
      {
        id: 'left',
        label: 'Move Left',
        disabled: index <= 0,
        onSelect: () => doc.moveSheet(index, index - 1),
      },
      {
        id: 'right',
        label: 'Move Right',
        disabled: index >= doc.sheets.length - 1,
        onSelect: () => doc.moveSheet(index, index + 1),
      },
      { type: 'separator' },
      {
        id: 'color',
        label: 'Tab Color…',
        onSelect: () => menu && setColorFor({ id, anchor: menu.anchor }),
      },
    ];
  };

  return (
    <div className="ws-tabs" role="tablist" aria-label="Sheets">
      <button
        type="button"
        className="ws-tab-nav"
        aria-label="Previous sheet"
        onClick={() => {
          const i = doc.sheets.findIndex((s) => s.id === ctrl.activeSheetId);
          if (i > 0) ctrl.setSheet(doc.sheets[i - 1]!.id);
        }}
      >
        ‹
      </button>
      <button
        type="button"
        className="ws-tab-nav"
        aria-label="Next sheet"
        onClick={() => {
          const i = doc.sheets.findIndex((s) => s.id === ctrl.activeSheetId);
          if (i < doc.sheets.length - 1) ctrl.setSheet(doc.sheets[i + 1]!.id);
        }}
      >
        ›
      </button>
      <div className="ws-tab-list">
        {doc.sheets.map((s, i) => {
          const active = s.id === ctrl.activeSheetId;
          return (
            <div
              key={s.id}
              role="tab"
              tabIndex={active ? 0 : -1}
              aria-selected={active}
              className={`ws-tab${active ? ' is-active' : ''}`}
              style={s.tabColor ? { boxShadow: `inset 0 -3px 0 ${s.tabColor}` } : undefined}
              draggable={renaming !== s.id}
              onDragStart={(e) => {
                dragFrom.current = i;
                e.dataTransfer.effectAllowed = 'move';
              }}
              onDragOver={(e) => e.preventDefault()}
              onDrop={(e) => {
                e.preventDefault();
                if (dragFrom.current !== undefined && dragFrom.current !== i)
                  doc.moveSheet(dragFrom.current, i);
                dragFrom.current = undefined;
              }}
              onClick={() => {
                if (ctrl.edit?.text.startsWith('=')) {
                  // Clicking another sheet while editing a formula points at it.
                  ctrl.activeSheetId = s.id;
                  ctrl.emit();
                } else ctrl.setSheet(s.id);
              }}
              onDoubleClick={() => startRename(s.id)}
              onContextMenu={(e) => {
                e.preventDefault();
                ctrl.setSheet(s.id);
                setMenu({ id: s.id, anchor: e.currentTarget });
              }}
              onKeyDown={(e) => {
                if (e.key === 'F2') startRename(s.id);
              }}
            >
              {renaming === s.id ? (
                <input
                  className="ws-tab-input"
                  aria-label="Sheet name"
                  autoFocus
                  value={draft}
                  maxLength={31}
                  onChange={(e) => setDraft(e.target.value)}
                  onBlur={finishRename}
                  onKeyDown={(e) => {
                    e.stopPropagation();
                    if (e.key === 'Enter') finishRename();
                    if (e.key === 'Escape') setRenaming(undefined);
                  }}
                />
              ) : (
                s.name
              )}
            </div>
          );
        })}
      </div>
      <button
        type="button"
        className="ws-tab-add"
        aria-label="New sheet"
        title="New sheet (Shift+F11)"
        onClick={() => ctrl.setSheet(doc.addSheet().id)}
      >
        +
      </button>
      <Menu
        items={menu ? menuItems(menu.id) : []}
        anchor={menu?.anchor ?? null}
        open={!!menu}
        onClose={() => setMenu(undefined)}
        placement="top-start"
        aria-label="Sheet"
      />
      <Menu
        items={[
          {
            type: 'custom',
            id: 'palette',
            render: (close) => (
              <ColorPalette
                value={doc.sheetById(colorFor?.id ?? -1)?.tabColor ?? null}
                automaticLabel="No Color"
                onPick={(c) => {
                  const s = colorFor && doc.sheetById(colorFor.id);
                  if (s) doc.setTabColor(s, c ?? undefined);
                  close();
                }}
              />
            ),
          },
        ]}
        anchor={colorFor?.anchor ?? null}
        open={!!colorFor}
        onClose={() => setColorFor(undefined)}
        placement="top-start"
        aria-label="Tab color"
      />
    </div>
  );
}
