import { useState } from 'react';
import { Menu, type MenuItemDef } from '@workdeck/ui';

export interface ContextMenuState {
  x: number;
  y: number;
  items: MenuItemDef[];
}

/** A right-click menu at the pointer, built on the kit's Menu. */
export function ContextMenu({ menu, onClose }: { menu: ContextMenuState | null; onClose(): void }) {
  const [anchor, setAnchor] = useState<HTMLDivElement | null>(null);
  return (
    <>
      <div
        ref={setAnchor}
        aria-hidden="true"
        style={{ position: 'fixed', left: menu?.x ?? 0, top: menu?.y ?? 0, width: 0, height: 0 }}
      />
      {menu && (
        <Menu
          key={`${menu.x},${menu.y}`}
          items={menu.items}
          anchor={anchor}
          open
          onClose={onClose}
          aria-label="Context menu"
        />
      )}
    </>
  );
}
