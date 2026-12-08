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
      className="spreadsheet-context-menu"
      style={{ position: "fixed", left, top, width: menuW, background: "#fff", borderRadius: 8, boxShadow: "0 8px 28px rgba(0,0,0,0.22)", border: "1px solid rgba(0,0,0,0.08)", padding: "4px", zIndex: 2000, userSelect: "none" }}
      onContextMenu={(e) => e.preventDefault()}
    >
      {items.map((it, i) =>
        it.separator ? (
          <div key={i} style={{ height: 1, background: "rgba(0,0,0,0.08)", margin: "4px 6px" }} />
        ) : (
          <button
            key={i}
            type="button"
            disabled={it.disabled}
            onClick={() => { it.onClick?.(); onClose(); }}
            style={{ display: "block", width: "100%", textAlign: "left", padding: "6px 12px", border: "none", background: "transparent", color: it.disabled ? "#c0c4cc" : "#2f3439", fontSize: 13, borderRadius: 6, cursor: it.disabled ? "default" : "pointer" }}
          >
            {it.label}
          </button>
        )
      )}
    </div>
  );
}
