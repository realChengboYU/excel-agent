/**
 * Spreadsheet context menu (right-click). Fixed-position popover with a list
 * of items; closes on outside click / Escape / item click.
 */

import { useEffect, useRef } from "react";

export interface ContextMenuItem {
  label?: string;
  onClick?: () => void;
  separator?: boolean;
  disabled?: boolean;
}

interface Props {
  x: number;
  y: number;
  items: ContextMenuItem[];
  onClose: () => void;
}

export default function ContextMenu({ x, y, items, onClose }: Props) {
  const ref = useRef<HTMLDivElement>(null);

  useEffect(() => {
    const onDown = (e: MouseEvent) => {
      if (ref.current && !ref.current.contains(e.target as Node)) onClose();
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "Escape") onClose();
    };
    window.addEventListener("mousedown", onDown);
    window.addEventListener("keydown", onKey);
    return () => {
      window.removeEventListener("mousedown", onDown);
      window.removeEventListener("keydown", onKey);
    };
  }, [onClose]);

  // Keep the menu within the viewport.
  const menuW = 176;
  const menuH = items.length * 30 + 16;
  const left = Math.min(x, window.innerWidth - menuW - 8);
  const top = Math.min(y, window.innerHeight - menuH - 8);

  return (
    <div
      ref={ref}
      className="spreadsheet-context-menu menu"
      style={{ left, top, width: menuW }}
      onContextMenu={(e) => e.preventDefault()}
    >
      {items.map((it, i) =>
        it.separator ? (
          <div key={i} className="menu-sep" />
        ) : (
          <button
            key={i}
            type="button"
            className="menu-item"
            disabled={it.disabled}
            onClick={() => { it.onClick?.(); onClose(); }}
          >
            {it.label}
          </button>
        )
      )}
    </div>
  );
}
