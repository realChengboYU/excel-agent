/**
 * Find / replace dialog for the active sheet.
 *
 * Searches the displayed cell values, lists matches as A1 references, and can
 * replace them all in the model (via `useWorkbook().setModel`).
 */

import { useMemo, useState, useCallback } from "react";
import { useWorkbook } from "../workbookStore";
import { colToLetter } from "../lib/gridGeometry";

interface Props {
  onClose: () => void;
}

interface Match {
  row: number;
  col: number;
  ref: string;
  value: string;
}

export default function FindReplaceDialog({ onClose }: Props) {
  const { model, setModel } = useWorkbook();
  const [find, setFind] = useState("");
  const [replace, setReplace] = useState("");
  const [matches, setMatches] = useState<Match[]>([]);
  const [searched, setSearched] = useState(false);
  const [replaced, setReplaced] = useState<number | null>(null);

  const sheet = model.sheets[model.activeSheet];

  const runFind = useCallback(() => {
    if (!find || !sheet) {
      setMatches([]);
      setSearched(false);
      return;
    }
    const out: Match[] = [];
    const needle = find;
    for (let r = 0; r < sheet.rows.length; r++) {
      const row = sheet.rows[r];
      if (!row) continue;
      for (let c = 0; c < row.length; c++) {
        const cell = row[c];
        const v = cell?.v;
        if (v == null) continue;
        if (String(v).includes(needle)) {
          out.push({ row: r, col: c, ref: `${colToLetter(c)}${r + 1}`, value: String(v).slice(0, 40) });
        }
      }
    }
    setMatches(out);
    setSearched(true);
    setReplaced(null);
  }, [find, sheet]);

  const replaceAll = useCallback(() => {
    if (!find || !sheet) return;
    const needle = find;
    let count = 0;
    const next = {
      ...model,
      sheets: model.sheets.map((s, i) =>
        i !== model.activeSheet
          ? s
          : {
              ...s,
              rows: s.rows.map((row) =>
                row.map((cell) => {
                  if (cell && cell.v != null && String(cell.v).includes(needle)) {
                    count++;
                    return { ...cell, v: String(cell.v).split(needle).join(replace) };
                  }
                  return cell;
                })
              ),
            }
      ),
    };
    setModel(next);
    setReplaced(count);
    runFind();
  }, [find, replace, model, setModel, runFind]);

  return (
    <div
      className="find-replace-overlay"
      style={{
        position: "fixed",
        inset: 0,
        zIndex: 200,
        background: "rgba(0,0,0,0.25)",
        display: "flex",
        alignItems: "flex-start",
        justifyContent: "center",
      }}
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose();
      }}
    >
      <div
        className="find-replace-dialog"
        style={{
          marginTop: 80,
          background: "#fff",
          borderRadius: 12,
          boxShadow: "0 12px 40px rgba(0,0,0,0.2)",
          padding: 16,
          width: 400,
          fontSize: 13,
        }}
      >
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12 }}>
          <strong>查找替换 · {sheet?.name}</strong>
          <button onClick={onClose} style={{ border: "none", background: "transparent", fontSize: 16, cursor: "pointer", color: "#6e6e73" }} aria-label="关闭">×</button>
        </div>

        <label style={{ display: "block", color: "#6e6e73", marginBottom: 4 }}>查找</label>
        <input
          autoFocus
          value={find}
          onChange={(e) => setFind(e.target.value)}
          onKeyDown={(e) => { if (e.key === "Enter") { e.preventDefault(); runFind(); } }}
          style={{ width: "100%", padding: "6px 8px", border: "1px solid rgba(0,0,0,0.14)", borderRadius: 6, boxSizing: "border-box" }}
        />

        <label style={{ display: "block", color: "#6e6e73", margin: "10px 0 4px" }}>替换为</label>
        <input
          value={replace}
          onChange={(e) => setReplace(e.target.value)}
          style={{ width: "100%", padding: "6px 8px", border: "1px solid rgba(0,0,0,0.14)", borderRadius: 6, boxSizing: "border-box" }}
        />

        <div style={{ display: "flex", gap: 8, marginTop: 12 }}>
          <button onClick={runFind} style={btnStyle}>查找下一个</button>
          <button onClick={replaceAll} style={btnStyle}>全部替换</button>
        </div>

        {searched ? (
          <div style={{ marginTop: 10, color: "#6e6e73" }}>
            {matches.length === 0 ? "没有找到匹配项" : `找到 ${matches.length} 个匹配项`}
            {replaced != null ? <span style={{ color: "#0071e3" }}> · 已替换 {replaced} 处</span> : null}
            <div style={{ maxHeight: 160, overflow: "auto", marginTop: 6 }}>
              {matches.slice(0, 60).map((m, i) => (
                <div key={i} style={{ padding: "3px 6px", borderBottom: "1px solid rgba(0,0,0,0.05)", display: "flex", gap: 8 }}>
                  <code style={{ color: "#0071e3", minWidth: 44 }}>{m.ref}</code>
                  <span style={{ overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }}>{m.value}</span>
                </div>
              ))}
            </div>
          </div>
        ) : null}
      </div>
    </div>
  );
}

const btnStyle: React.CSSProperties = {
  flex: 1,
  padding: "7px 0",
  border: "1px solid rgba(0,0,0,0.14)",
  borderRadius: 6,
  background: "#fbfbfd",
  cursor: "pointer",
  color: "#1d1d1f",
};
