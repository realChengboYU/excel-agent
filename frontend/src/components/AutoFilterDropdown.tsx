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
      className="autofilter-dropdown"
      style={{ position: "fixed", left: x, top: y, width: 230, background: "#fff", borderRadius: 10, boxShadow: "0 10px 36px rgba(0,0,0,0.22)", border: "1px solid rgba(0,0,0,0.08)", padding: 8, zIndex: 900 }}
      onMouseDown={(e) => e.stopPropagation()}
    >
      <input
        autoFocus
        placeholder="搜索…"
        value={search}
        onChange={(e) => setSearch(e.target.value)}
        style={{ width: "100%", boxSizing: "border-box", padding: "4px 8px", fontSize: 13, border: "1px solid rgba(0,0,0,0.14)", borderRadius: 6, marginBottom: 6, outline: "none" }}
      />
      <button type="button" onClick={toggleAll} style={{ fontSize: 12, color: "#0071e3", background: "none", border: "none", cursor: "pointer", marginBottom: 4 }}>
        {allShownSelected ? "全不选" : "全选"}
      </button>
      <div style={{ maxHeight: 200, overflow: "auto", borderTop: "1px solid rgba(0,0,0,0.06)", paddingTop: 4 }}>
        {shown.map((u) => {
          const key = String(u.value);
          const checked = selected.has(key);
          return (
            <label key={key} style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 13, padding: "2px 2px", cursor: "pointer", whiteSpace: "nowrap", overflow: "hidden", textOverflow: "ellipsis" }}>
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
              <span style={{ flex: 1, overflow: "hidden", textOverflow: "ellipsis" }}>{key}</span>
              <span style={{ color: "#9aa0a6", fontSize: 11 }}>{u.count}</span>
            </label>
          );
        })}
        {shown.length === 0 && <div style={{ fontSize: 12, color: "#9aa0a6", padding: "4px 2px" }}>无匹配项</div>}
      </div>
      <div style={{ display: "flex", justifyContent: "flex-end", gap: 8, marginTop: 8 }}>
        <button type="button" onClick={() => { onClear(); onClose(); }} style={{ padding: "3px 10px", fontSize: 13, border: "1px solid rgba(0,0,0,0.14)", borderRadius: 6, background: "#fff", cursor: "pointer" }}>清除</button>
        <button type="button" onClick={() => { setSelected(new Set()); setSearch(""); onClose(); }} style={{ padding: "3px 10px", fontSize: 13, border: "1px solid rgba(0,0,0,0.14)", borderRadius: 6, background: "#fff", cursor: "pointer" }}>取消</button>
        <button type="button" onClick={() => { onApply({ allowed: selected, search }); onClose(); }} style={{ padding: "3px 12px", fontSize: 13, border: "none", borderRadius: 6, background: "#0071e3", color: "#fff", cursor: "pointer" }} disabled={!hasSelection && !search}>应用</button>
      </div>
    </div>
  );
}
