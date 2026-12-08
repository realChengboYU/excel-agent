/**
 * Auto-filter dropdown for a single column. Shows unique values with counts,
 * a search box, Select-All/None. Applies a filter that GRAYS OUT (not hides)
 * non-matching rows — the reference behaviour. Pure presentation; the grid owns
 * the filter criteria state.
 */

import { useMemo, useState } from "react";
import type { FilterValue, FilterCriteria } from "../lib/filter";

interface Props {
  x: number;
  y: number;
  unique: FilterValue[];
  initial: FilterCriteria;
  onApply: (criteria: FilterCriteria) => void;
  onClear: () => void;
  onClose: () => void;
}

export default function AutoFilterDropdown({ x, y, unique, initial, onApply, onClear, onClose }: Props) {
  const [selected, setSelected] = useState<Set<string>>(new Set(initial.allowed));
  const [search, setSearch] = useState(initial.search);
  const hasSelection = selected.size > 0;

  const shown = useMemo(
    () => unique.filter((u) => String(u.value).toLowerCase().includes(search.toLowerCase())),
    [unique, search]
  );

  const allShownSelected = shown.length > 0 && shown.every((u) => selected.has(String(u.value)));

  const toggleAll = () => {
    if (allShownSelected) {
      const next = new Set(selected);
      for (const u of shown) next.delete(String(u.value));
      setSelected(next);
    } else {
      const next = new Set(selected);
      for (const u of shown) next.add(String(u.value));
      setSelected(next);
    }
  };

  return (
    <div
      className="autofilter-dropdown menu"
      style={{ left: x, top: y, width: 232 }}
      onMouseDown={(e) => e.stopPropagation()}
    >
      <input
        autoFocus
        placeholder="搜索…"
        value={search}
        onChange={(e) => setSearch(e.target.value)}
        className="ui-input"
        style={{ width: "100%", boxSizing: "border-box", marginBottom: 6 }}
      />
      <button type="button" onClick={toggleAll} className="tb-text" style={{ padding: "0 4px", height: 24, fontSize: 12, marginBottom: 2 }}>
        {allShownSelected ? "全不选" : "全选"}
      </button>
      <div style={{ maxHeight: 200, overflow: "auto", borderTop: "1px solid var(--border)", paddingTop: 4 }}>
        {shown.map((u) => {
          const key = String(u.value);
          const checked = selected.has(key);
          return (
            <label key={key} style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 13, padding: "3px 6px", borderRadius: 6, cursor: "pointer", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis", transition: "background 0.1s" }}>
              <input
                type="checkbox"
                checked={checked}
                onChange={() => {
                  const next = new Set(selected);
                  if (next.has(key)) next.delete(key);
                  else next.add(key);
                  setSelected(next);
                }}
              />
              <span style={{ flex: 1, overflow: "hidden", textOverflow: "ellipsis" }}>{u.raw ?? key}</span>
              <span style={{ color: "var(--text-3)", fontSize: 11 }}>{u.count}</span>
            </label>
          );
        })}
        {shown.length === 0 && <div style={{ fontSize: 12, color: "var(--text-3)", padding: "4px 6px" }}>无匹配项</div>}
      </div>
      <div style={{ display: "flex", justifyContent: "flex-end", gap: 8, marginTop: 8 }}>
        <button type="button" onClick={() => { onClear(); onClose(); }} className="btn-ghost" style={{ height: 26, padding: "0 10px" }}>清除</button>
        <button type="button" onClick={() => { setSelected(new Set()); setSearch(""); onClose(); }} className="btn-ghost" style={{ height: 26, padding: "0 10px" }}>取消</button>
        <button type="button" onClick={() => { onApply({ allowed: selected, search }); onClose(); }} className="btn-primary" style={{ height: 26, padding: "0 12px" }} disabled={!hasSelection && !search}>应用</button>
      </div>
    </div>
  );
}
