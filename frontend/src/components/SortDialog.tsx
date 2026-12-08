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
      className="dialog-overlay"
      onMouseDown={(e) => { if (e.target === e.currentTarget) onClose(); }}
    >
      <div className="dialog">
        <div className="dialog-title">排序</div>
        {levels.map((l, i) => (
          <div key={i} style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 8 }}>
            <span style={{ fontSize: 12, color: "var(--text-2)", width: 40 }}>{i === 0 ? "主要" : `次要${i}`}</span>
            <select value={l.col} onChange={(e) => update(i, { col: Number(e.target.value) })} className="ui-select" style={{ flex: 1 }}>
              {availableCols.map((letter, idx) => (
                <option key={idx} value={idx}>{letter} 列</option>
              ))}
            </select>
            <select value={l.dir} onChange={(e) => update(i, { dir: e.target.value as SortLevel["dir"] })} className="ui-select" style={{ width: 92 }}>
              {DIR_OPTIONS.map((o) => (
                <option key={o.value} value={o.value}>{o.label}</option>
              ))}
            </select>
            <button type="button" onClick={() => setLevels((ls) => ls.filter((_, idx) => idx !== i))} disabled={levels.length <= 1} className="btn-ghost" style={{ padding: "0 8px", height: 26 }}>✕</button>
          </div>
        ))}
        <button type="button" onClick={() => setLevels((ls) => [...ls, { col: 0, dir: "asc" }])} className="btn-ghost" style={{ marginBottom: 10 }}>+ 添加排序条件</button>
        <label style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 13, marginBottom: 14, cursor: "pointer" }}>
          <input type="checkbox" checked={hasHeader} onChange={(e) => setHasHeader(e.target.checked)} />
          首行作为表头（不参与排序）
        </label>
        <div style={{ display: "flex", justifyContent: "flex-end", gap: 8 }}>
          <button type="button" onClick={onClose} className="btn-ghost">取消</button>
          <button type="button" onClick={() => onApply(levels, hasHeader)} className="btn-primary">确定</button>
        </div>
      </div>
    </div>
  );
}
