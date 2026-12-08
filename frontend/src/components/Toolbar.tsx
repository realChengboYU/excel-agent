/**
 * Formatting toolbar modeled on the reference (docentra) spreadsheet toolbar.
 *
 * Applies a partial `CellStyle` to the current selection range via
 * `setCellFormat`, so formatting round-trips through xlsx export. The toolbar
 * reads the current selection + active cell from the workbook store, and shows
 * the active cell's format (bold/align/fontSize/color/numFmt) as its state.
 *
 * Controls: undo/redo, font size, B/I/U/wrap, alignment, fill & text color,
 * number format, sort asc/desc/multi, auto-fit columns. Right side: 复制工作表 /
 * 导出 / CSV / 导入.
 */

import { useCallback, useRef, useState, type ChangeEvent } from "react";
import { useWorkbook } from "../workbookStore";
import { setCellFormat, duplicateSheet } from "../lib/format";
import { quickSort, sortRange, type SortLevel } from "../lib/sort";
import { autofitColWidth } from "../lib/autoFit";
import { resolveColor } from "../lib/workbookModel";
import type { Cell, WorkbookModel } from "../lib/workbookModel";
import type { ExcelWorkbookHandle } from "./ExcelWorkbook";
import { importFile, exportXlsx, exportCsv, type ValidationReport } from "../lib/fileIo";
import SortDialog from "./SortDialog";
import FindReplaceDialog from "./FindReplaceDialog";

interface ToolbarProps {
  model: WorkbookModel;
  gridRef: React.RefObject<ExcelWorkbookHandle | null>;
  onImport: (report: ValidationReport) => void;
}

const FONT_SIZES = [8, 9, 10, 11, 12, 13, 14, 16, 18, 20, 24, 28, 32, 36, 48, 64, 72];

const NUM_FMT_OPTIONS: { key: string; label: string; code: string }[] = [
  { key: "general", label: "常规", code: "" },
  { key: "number", label: "数值", code: "#,##0.00" },
  { key: "currency", label: "货币", code: "¥#,##0.00" },
  { key: "percent", label: "百分比", code: "0.00%" },
  { key: "scientific", label: "科学", code: "0.00E+00" },
  { key: "date", label: "日期", code: "yyyy-mm-dd" },
  { key: "text", label: "文本", code: "@" },
];

function numFmtToCategory(numFmt?: string): string {
  const f = numFmt ?? "";
  return NUM_FMT_OPTIONS.find((o) => o.code === f)?.key ?? "general";
}
function categoryToNumFmt(key: string): string {
  return NUM_FMT_OPTIONS.find((o) => o.key === key)?.code ?? "";
}
function hexToColorRef(hex: string): { argb: string } | undefined {
  const m = /^#?([0-9a-fA-F]{6})$/.exec(hex);
  if (!m) return undefined;
  return { argb: `FF${m[1].toUpperCase()}` };
}

const btn = (active?: boolean): React.CSSProperties => ({
  minWidth: 26,
  height: 26,
  display: "inline-flex",
  alignItems: "center",
  justifyContent: "center",
  borderRadius: 5,
  border: "none",
  background: active ? "#e8f1ff" : "transparent",
  color: active ? "#1d6fe8" : "#5f6469",
  cursor: "pointer",
  fontSize: 12,
  transition: "background 0.1s",
});
const Divider = () => <span style={{ width: 1, height: 20, background: "#e6e8eb", margin: "0 4px" }} />;

const ACCEPT = ".xlsx,.xlsm,.xlsb,.xls,.csv";

export default function Toolbar({ model, gridRef, onImport }: ToolbarProps) {
  const { undo, redo, canUndo, canRedo, selection, setModel } = useWorkbook();
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [sortOpen, setSortOpen] = useState(false);
  const [findOpen, setFindOpen] = useState(false);

  const sheet = model.sheets[model.activeSheet];
  const selRange = {
    startRow: Math.min(selection.startRow, selection.endRow),
    startCol: Math.min(selection.startCol, selection.endCol),
    endRow: Math.max(selection.startRow, selection.endRow),
    endCol: Math.max(selection.startCol, selection.endCol),
  };
  const activeCell: Cell | undefined = sheet?.rows[selection.activeRow]?.[selection.activeCol];
  const format = activeCell?.c;

  const applyFormat = useCallback((fmt: Partial<NonNullable<Cell["c"]>>) => {
    setModel(setCellFormat(model, model.activeSheet, selRange, fmt));
  }, [model, selRange, setModel]);

  const applySort = useCallback((levels: SortLevel[], hasHeader: boolean) => {
    setSortOpen(false);
    if (levels.length === 0) return;
    setModel(sortRange(model, model.activeSheet, { startRow: selRange.startRow, endRow: selRange.endRow }, levels, hasHeader));
  }, [model, selRange, setModel]);

  const handleQuickSort = useCallback((dir: "asc" | "desc") => {
    setModel(quickSort(model, model.activeSheet, { startRow: selRange.startRow, endRow: selRange.endRow }, selection.activeCol, dir, true));
  }, [model, selRange, selection.activeCol, setModel]);

  const handleAutoFitCols = useCallback(() => {
    if (!sheet) return;
    let next = model;
    for (let c = selRange.startCol; c <= selRange.endCol; c++) {
      const w = autofitColWidth(sheet.rows, c);
      next = { ...next, sheets: next.sheets.map((s, i) => (i === model.activeSheet ? { ...s, columnWidths: { ...(s.columnWidths ?? {}), [c]: w } } : s)) };
    }
    setModel(next);
  }, [model, sheet, selRange, setModel]);

  const handleDuplicateSheet = useCallback(() => {
    setModel(duplicateSheet(model, model.activeSheet));
  }, [model, setModel]);

  const handlePickFile = () => fileInputRef.current?.click();

  const handleFileChange = async (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = "";
    if (!file) return;
    setBusy(true);
    setError(null);
    try {
      const res = await importFile(file);
      gridRef.current?.applyModel(res.model);
      onImport(res.report);
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setBusy(false);
    }
  };

  const handleExportXlsx = async () => {
    try { await exportXlsx(model); } catch (err) { setError(err instanceof Error ? err.message : String(err)); }
  };
  const handleExportCsv = () => {
    try {
      const text = exportCsv(model);
      const blob = new Blob([text], { type: "text/csv;charset=utf-8" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = `${sheet?.name ?? "workbook"}.csv`;
      document.body.appendChild(a); a.click(); document.body.removeChild(a);
      URL.revokeObjectURL(url);
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    }
  };

  const currentAlign = format?.align || "left";
  const numFmtKey = numFmtToCategory(format?.numFmt);
  const size = format?.fontSize || 13;

  return (
    <div className="toolbar" style={{ display: "flex", alignItems: "center", gap: 2, padding: "4px 8px", borderBottom: "1px solid rgba(0,0,0,0.08)", background: "#fbfbfd", flexWrap: "nowrap", overflowX: "auto", userSelect: "none" }}>
      <button type="button" style={btn()} onClick={undo} disabled={!canUndo} title="撤销 (Ctrl+Z)">
        <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M3 10h10a5 5 0 0 1 0 10H9" /><polyline points="7 14 3 10 7 6" /></svg>
      </button>
      <button type="button" style={btn()} onClick={redo} disabled={!canRedo} title="重做 (Ctrl+Y)">
        <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M21 10H11a5 5 0 0 0 0 10h4" /><polyline points="17 14 21 10 17 6" /></svg>
      </button>
      <Divider />

      {/* Font size */}
      <select value={size} onChange={(e) => { const s = parseInt(e.target.value, 10); if (!isNaN(s)) applyFormat({ fontSize: s }); }} style={selStyle} title="字号">
        {FONT_SIZES.map((s) => <option key={s} value={s}>{s}</option>)}
      </select>

      <button type="button" style={btn(format?.bold)} onClick={() => applyFormat({ bold: !format?.bold })} title="加粗 (Ctrl+B)">B</button>
      <button type="button" style={{ ...btn(format?.italic), fontStyle: "italic" }} onClick={() => applyFormat({ italic: !format?.italic })} title="斜体 (Ctrl+I)">I</button>
      <button type="button" style={{ ...btn(!!format?.underline), textDecoration: "underline" }} onClick={() => applyFormat({ underline: !format?.underline })} title="下划线 (Ctrl+U)">U</button>
      <button type="button" style={btn(format?.wrapText)} onClick={() => applyFormat({ wrapText: !format?.wrapText })} title="自动换行">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round"><path d="M3 6h18M3 12h15a3 3 0 1 1 0 6h-4" /></svg>
      </button>
      <Divider />

      {/* Alignment */}
      <button type="button" style={btn(currentAlign === "left")} onClick={() => applyFormat({ align: "left" })} title="左对齐">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round"><path d="M3 6h18M3 12h10M3 18h14" /></svg>
      </button>
      <button type="button" style={btn(currentAlign === "center")} onClick={() => applyFormat({ align: "center" })} title="居中对齐">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round"><path d="M3 6h18M6 12h12M5 18h14" /></svg>
      </button>
      <button type="button" style={btn(currentAlign === "right")} onClick={() => applyFormat({ align: "right" })} title="右对齐">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round"><path d="M3 6h18M11 12h10M7 18h14" /></svg>
      </button>
      <Divider />

      {/* Colors */}
      <ColorButton label="填充颜色" color={resolveColor(format?.fill) ?? "#ffffff"} onChange={(hex) => applyFormat({ fill: hexToColorRef(hex) })} type="fill" />
      <ColorButton label="文字颜色" color={resolveColor(format?.color) ?? "#111111"} onChange={(hex) => applyFormat({ color: hexToColorRef(hex) })} type="text" />
      <Divider />

      {/* Number format */}
      <select value={numFmtKey} onChange={(e) => applyFormat({ numFmt: categoryToNumFmt(e.target.value) })} style={{ ...selStyle, width: 72 }} title="数字格式">
        {NUM_FMT_OPTIONS.map((o) => <option key={o.key} value={o.key}>{o.label}</option>)}
      </select>
      <Divider />

      {/* Sort */}
      <button type="button" style={btn()} onClick={() => handleQuickSort("asc")} title="升序排序">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M3 6h12M3 12h8M3 18h4" /><path d="M18 4v16" /><polyline points="15 7 18 4 21 7" /></svg>
      </button>
      <button type="button" style={btn()} onClick={() => handleQuickSort("desc")} title="降序排序">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M3 6h12M3 12h8M3 18h4" /><path d="M18 20V4" /><polyline points="15 17 18 20 21 17" /></svg>
      </button>
      <button type="button" style={btn()} onClick={() => setSortOpen(true)} title="多级排序">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M3 6h12M3 12h8M3 18h4" /><path d="M17 4v16" /><polyline points="14 7 17 4 20 7" /><polyline points="14 17 17 20 20 17" /></svg>
      </button>
      <button type="button" style={btn()} onClick={handleAutoFitCols} title="自适应列宽">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M21 3H3v18h18V3z" /><path d="M9 3v18M15 3v18M3 9h18M3 15h18" /></svg>
      </button>
      <button type="button" style={btn()} onClick={() => setFindOpen(true)} title="查找替换 (Ctrl+F)">
        <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round"><circle cx="11" cy="11" r="7" /><path d="m20 20-3.5-3.5" /></svg>
      </button>

      {/* Right: file ops */}
      <div style={{ marginLeft: "auto", display: "flex", alignItems: "center", gap: 4 }}>
        <button type="button" onClick={handleDuplicateSheet} style={textBtn} title="复制当前工作表">复制工作表</button>
        <button type="button" onClick={handleExportXlsx} style={textBtn} title="导出 Excel">导出</button>
        <button type="button" onClick={handleExportCsv} style={textBtn} title="导出 CSV">CSV</button>
        <button type="button" onClick={handlePickFile} disabled={busy} style={{ ...textBtn, color: "#1d6fe8", background: "#e8f1ff", fontWeight: 600 }} title="导入 Excel">{busy ? "导入中…" : "导入"}</button>
        <input ref={fileInputRef} type="file" accept={ACCEPT} onChange={handleFileChange} style={{ display: "none" }} />
      </div>

      {error ? <span style={{ color: "#d33", fontSize: 12, marginLeft: 8 }}>{error}</span> : null}
      {sortOpen && (
        <SortDialog
          availableCols={Array.from({ length: Math.min(26, 200) }, (_, i) => String.fromCharCode(65 + i))}
          initialLevels={[]}
          onApply={applySort}
          onClose={() => setSortOpen(false)}
        />
      )}
      {findOpen ? <FindReplaceDialog onClose={() => setFindOpen(false)} /> : null}
    </div>
  );
}

const selStyle: React.CSSProperties = {
  height: 24,
  padding: "0 4px",
  border: "1px solid #e0e2e5",
  borderRadius: 5,
  background: "#fff",
  fontSize: 12,
  color: "#3a3f45",
  outline: "none",
  cursor: "pointer",
  width: 44,
};
const textBtn: React.CSSProperties = {
  height: 26,
  padding: "0 8px",
  borderRadius: 5,
  border: "none",
  background: "transparent",
  color: "#5f6469",
  fontSize: 12,
  cursor: "pointer",
  whiteSpace: "nowrap",
};

function ColorButton({ label, color, onChange, type }: { label: string; color: string; onChange: (hex: string) => void; type: "fill" | "text" }) {
  const [open, setOpen] = useState(false);
  return (
    <div style={{ position: "relative" }}>
      <button type="button" style={btn()} title={label} onClick={() => setOpen((o) => !o)}>
        {type === "text" ? (
          <span style={{ fontSize: 12, fontWeight: 700, color, lineHeight: 1 }}>A</span>
        ) : (
          <svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="2" strokeLinecap="round" strokeLinejoin="round"><path d="M12 2L2 7l10 5 10-5-10-5z" /><path d="M2 12l10 5 10-5" /></svg>
        )}
        <span style={{ width: 14, height: 3, borderRadius: 1, background: color, border: "1px solid #d1d5db", marginTop: 1 }} />
      </button>
      {open && (
        <div style={{ position: "absolute", top: 30, left: 0, zIndex: 100, background: "#fff", borderRadius: 6, boxShadow: "0 4px 16px rgba(0,0,0,0.15)", padding: 8 }}>
          <input type="color" defaultValue={color} onChange={(e) => { onChange(e.target.value); setOpen(false); }} style={{ width: 120, height: 40, border: "none", cursor: "pointer" }} />
          <button type="button" onClick={() => setOpen(false)} style={{ display: "block", width: "100%", marginTop: 6, padding: "3px 0", border: "1px solid #e0e2e5", borderRadius: 5, background: "#fff", fontSize: 12, cursor: "pointer" }}>取消</button>
        </div>
      )}
    </div>
  );
}
