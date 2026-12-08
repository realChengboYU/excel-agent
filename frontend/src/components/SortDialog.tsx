/**
 * Multi-level sort dialog. The user can add / remove sort levels, each with a
 * column letter and asc/desc, plus a "has header row" checkbox. On apply it
 * calls `onApply(levels, hasHeader)`.
 */

import { useState } from "react";
import type { SortLevel } from "../lib/sort";

interface Props {
  availableCols: string[]; // column letters, e.g. ["A","B","C"]
  initialLevels: SortLevel[];
  onApply: (levels: SortLevel[], hasHeader: boolean) => void;
  onClose: () => void;
}

const DIR_OPTIONS: { value: SortLevel["dir"]; label: string }[] = [
  { value: "asc", label: "升序" },
  { value: "desc", label: "降序" },
];

export default function SortDialog({ availableCols, initialLevels, onApply, onClose }: Props) {
  const [levels, setLevels] = useState<SortLevel[]>(initialLevels.length ? initialLevels : [{ col: 0, dir: "asc" }]);
  const [hasHeader, setHasHeader] = useState(true);

  const update = (i: number, patch: Partial<SortLevel>) =>
    setLevels((ls) => ls.map((l, idx) => (idx === i ? { ...l, ...patch } : l)));

  return (
    <div
      className="sort-dialog-overlay"
      style={{ position: "fixed", inset: 0, zIndex: 1000, background: "rgba(0,0,0,0.12)", display: "flex", alignItems: "flex-start", justifyContent: "center", paddingTop: 80 }}
      onMouseDown={(e) => { if (e.target === e.currentTarget) onClose(); }}
    >
      <div className="sort-dialog" style={{ width: 360, background: "#fff", borderRadius: 10, padding: 16, boxShadow: "0 12px 40px rgba(0,0,0,0.22)", border: "1px solid rgba(0,0,0,0.08)" }}>
        <div style={{ fontSize: 14, fontWeight: 600, marginBottom: 10 }}>排序</div>
        {levels.map((l, i) => (
          <div key={i} style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 8 }}>
            <span style={{ fontSize: 12, color: "#6e6e73", width: 40 }}>{i === 0 ? "主要" : `次要${i}`}</span>
            <select value={l.col} onChange={(e) => update(i, { col: Number(e.target.value) })} style={{ flex: 1, padding: "4px 6px", fontSize: 13, border: "1px solid rgba(0,0,0,0.14)", borderRadius: 6, background: "#fff" }}>
              {availableCols.map((letter, idx) => (
                <option key={idx} value={idx}>{letter} 列</option>
              ))}
            </select>
            <select value={l.dir} onChange={(e) => update(i, { dir: e.target.value as SortLevel["dir"] })} style={{ width: 92, padding: "4px 6px", fontSize: 13, border: "1px solid rgba(0,0,0,0.14)", borderRadius: 6, background: "#fff" }}>
              {DIR_OPTIONS.map((o) => (
                <option key={o.value} value={o.value}>{o.label}</option>
              ))}
            </select>
            <button type="button" onClick={() => setLevels((ls) => ls.filter((_, idx) => idx !== i))} disabled={levels.length <= 1} style={{ padding: "3px 8px", fontSize: 13, border: "1px solid rgba(0,0,0,0.14)", borderRadius: 6, background: "#fff", cursor: levels.length <= 1 ? "default" : "pointer" }}>✕</button>
          </div>
        ))}
        <button type="button" onClick={() => setLevels((ls) => [...ls, { col: 0, dir: "asc" }])} style={{ padding: "4px 10px", fontSize: 13, border: "1px solid rgba(0,0,0,0.14)", borderRadius: 6, background: "#fff", cursor: "pointer", marginBottom: 10 }}>+ 添加排序条件</button>
        <label style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 13, marginBottom: 14, cursor: "pointer" }}>
          <input type="checkbox" checked={hasHeader} onChange={(e) => setHasHeader(e.target.checked)} />
          首行作为表头（不参与排序）
        </label>
        <div style={{ display: "flex", justifyContent: "flex-end", gap: 8 }}>
          <button type="button" onClick={onClose} style={{ padding: "5px 14px", fontSize: 13, border: "1px solid rgba(0,0,0,0.14)", borderRadius: 6, background: "#fff", cursor: "pointer" }}>取消</button>
          <button type="button" onClick={() => onApply(levels, hasHeader)} style={{ padding: "5px 14px", fontSize: 13, border: "none", borderRadius: 6, background: "#0071e3", color: "#fff", cursor: "pointer" }}>确定</button>
        </div>
      </div>
    </div>
  );
}
