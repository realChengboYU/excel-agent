/**
 * Hand-written spreadsheet view (replaces the Univer grid).
 *
 * Composes: FormulaBar + <SpreadsheetGrid> + SheetTabs.
 * The grid is the source of truth for user edits; it reports changes through
 * `onModelChange`. `applyModel(model)` lets the agent / toolbar push a new
 * workbook in one call (it forwards to `onModelChange`).
 */

import { forwardRef, useImperativeHandle, useState, useCallback, useEffect } from "react";
import type { WorkbookModel } from "../lib/workbookModel";
import SpreadsheetGrid from "./SpreadsheetGrid";
import ContextMenu from "./ContextMenu";

export interface ExcelWorkbookHandle {
  /** Replace the workbook content with a new model (used to push agent actions). */
  applyModel: (model: WorkbookModel) => void;
}

export interface ExcelWorkbookProps {
  model: WorkbookModel;
  onModelChange?: (model: WorkbookModel) => void;
  onSelectionChange?: (sel: { activeRow: number; activeCol: number; startRow: number; startCol: number; endRow: number; endCol: number }) => void;
}

const ExcelWorkbook = forwardRef<ExcelWorkbookHandle, ExcelWorkbookProps>(
  function ExcelWorkbook({ model, onModelChange, onSelectionChange }, ref) {
    // Active cell tracked for the formula bar name box.
    const [activeCell, setActiveCell] = useState<{ row: number; col: number }>({ row: 0, col: 0 });
    const [formula, setFormula] = useState<string>("");
    const [tabMenu, setTabMenu] = useState<{ x: number; y: number; index: number } | null>(null);
    const [renaming, setRenaming] = useState<number | null>(null);
    const [renameValue, setRenameValue] = useState<string>("");

    const updateModel = useCallback(
      (next: WorkbookModel) => onModelChange?.(next),
      [onModelChange]
    );

    useImperativeHandle(
      ref,
      () => ({ applyModel: (m) => updateModel(m) }),
      [updateModel]
    );

    const sheet = model.sheets[model.activeSheet];
    const activeRow = sheet?.rows[activeCell.row];
    const activeCellData = activeRow?.[activeCell.col];
    const activeValue = activeCellData?.v ?? "";
    const activeRef = `${String.fromCharCode(65 + activeCell.col)}${activeCell.row + 1}`;

    const handleActiveCellChange = useCallback((row: number, col: number) => {
      setActiveCell({ row, col });
      const sh = model.sheets[model.activeSheet];
      setFormula(sh?.rows[row]?.[col]?.v != null ? String(sh.rows[row][col].v) : "");
    }, [model]);

    // Keep the formula bar in sync when the model is swapped (e.g. an import).
    const activeSheetId = model.sheets[model.activeSheet]?.name;
    useEffect(() => {
      const sh = model.sheets[model.activeSheet];
      const v = sh?.rows[activeCell.row]?.[activeCell.col]?.v;
      setFormula(v == null ? "" : String(v));
      // eslint-disable-next-line react-hooks/exhaustive-deps
    }, [model, activeSheetId]);

    const handleFormulaChange = useCallback((value: string) => {
      setFormula(value);
    }, []);

    const handleFormulaCommit = useCallback(() => {
      // Write the formula-bar value into the active cell.
      const sh = model.sheets[model.activeSheet];
      if (!sh) return;
      const row = sh.rows[activeCell.row];
      if (!row) return;
      const next = {
        ...model,
        sheets: model.sheets.map((s, i) =>
          i === model.activeSheet
            ? {
                ...s,
                rows: s.rows.map((r2, rIdx) =>
                  rIdx === activeCell.row
                    ? r2.map((cc, cIdx) => (cIdx === activeCell.col ? { ...(cc ?? {}), v: formula } : cc))
                    : r2
                ),
              }
            : s
        ),
      };
      updateModel(next);
    }, [model, activeCell, formula, updateModel]);

    // Rebuild `formula` when the active cell's value changes (e.g. a drag edit).
    const shownFormula = String(sheet?.rows[activeCell.row]?.[activeCell.col]?.v ?? "");
    const formulaBarValue = formula !== "" || shownFormula === "" ? formula : shownFormula;

    const switchSheet = useCallback(
      (index: number) => {
        updateModel({ ...model, activeSheet: index });
        setActiveCell({ row: 0, col: 0 });
        setFormula("");
      },
      [model, updateModel]
    );

    const addSheet = useCallback(() => {
      const names = new Set(model.sheets.map((s) => s.name));
      let n = model.sheets.length + 1;
      let name = `Sheet${n}`;
      while (names.has(name)) name = `Sheet${++n}`;
      const next: WorkbookModel = {
        ...model,
        activeSheet: model.sheets.length,
        sheets: [...model.sheets, { name, rows: [[]] }],
      };
      updateModel(next);
      setActiveCell({ row: 0, col: 0 });
      setFormula("");
    }, [model, updateModel]);

    const startRename = useCallback((index: number) => {
      setRenaming(index);
      setRenameValue(model.sheets[index]?.name ?? "");
    }, [model]);

    const commitRename = useCallback(
      (index: number) => {
        const name = renameValue.trim();
        setRenaming(null);
        if (!name || name === model.sheets[index]?.name) return;
        updateModel({ ...model, sheets: model.sheets.map((s, i) => (i === index ? { ...s, name } : s)) });
        setActiveCell({ row: 0, col: 0 });
        setFormula("");
      },
      [renameValue, model, updateModel]
    );

    const deleteSheet = useCallback(
      (index: number) => {
        if (model.sheets.length <= 1) return;
        let nextActive = model.activeSheet;
        const sheets = model.sheets.filter((_, i) => i !== index);
        if (index < model.activeSheet) nextActive = model.activeSheet - 1;
        else if (index === model.activeSheet) nextActive = Math.min(index, sheets.length - 1);
        updateModel({ ...model, activeSheet: nextActive, sheets });
        setActiveCell({ row: 0, col: 0 });
        setFormula("");
        setTabMenu(null);
      },
      [model, updateModel]
    );

    return (
      <div className="excel-workbook" style={{ display: "flex", flexDirection: "column", height: "100%" }}>
        {/* Formula bar */}
        <div className="formula-bar" style={{ display: "flex", alignItems: "center", gap: 8, padding: "6px 10px", borderBottom: "1px solid rgba(0,0,0,0.08)", background: "#fbfbfd" }}>
          <span style={{ minWidth: 62, fontSize: 12, color: "#6e6e73", textAlign: "center", border: "1px solid rgba(0,0,0,0.14)", borderRadius: 6, padding: "3px 4px", background: "#fff", userSelect: "text" }}>{activeRef}</span>
          <span style={{ color: "#6e6e73", fontSize: 13, fontStyle: "italic", userSelect: "none" }}>fx</span>
          <input
            style={{ flex: 1, fontSize: 13, padding: "4px 8px", border: "1px solid rgba(0,0,0,0.14)", borderRadius: 6, outline: "none", background: "#fff", color: "#1d1d1f" }}
            value={formulaBarValue}
            onChange={(e) => handleFormulaChange(e.target.value)}
            onBlur={handleFormulaCommit}
            onKeyDown={(e) => {
              if (e.key === "Enter") { e.preventDefault(); handleFormulaCommit(); }
            }}
          />
        </div>

        {/* Grid */}
        <div style={{ flex: 1, minHeight: 0 }}>
          <SpreadsheetGrid
            model={model}
            onModelChange={updateModel}
            onActiveCellChange={handleActiveCellChange}
            onSelectionChange={onSelectionChange}
          />
        </div>

        {/* Sheet tabs */}
        <div className="sheet-tabs" style={{ display: "flex", alignItems: "center", gap: 0, borderTop: "1px solid rgba(0,0,0,0.08)", background: "#fbfbfd", overflowX: "auto", padding: "2px 6px" }}>
          <button
            type="button"
            onClick={addSheet}
            title="新建工作表"
            style={{ display: "inline-flex", alignItems: "center", justifyContent: "center", width: 26, height: 26, marginRight: 4, border: "none", background: "transparent", color: "#0071e3", fontSize: 18, lineHeight: 1, cursor: "pointer", borderRadius: 6, flexShrink: 0 }}
          >+</button>
          {model.sheets.map((s, i) => (
            <div
              key={s.name + i}
              onClick={() => switchSheet(i)}
              onContextMenu={(e) => { e.preventDefault(); e.stopPropagation(); setTabMenu({ x: e.clientX, y: e.clientY, index: i }); }}
              style={{
                padding: "5px 14px",
                fontSize: 12,
                border: "none",
                background: i === model.activeSheet ? "#fff" : "transparent",
                color: i === model.activeSheet ? "#1d1d1f" : "#6e6e73",
                borderBottom: i === model.activeSheet ? "2px solid #0071e3" : "2px solid transparent",
                cursor: "pointer",
                whiteSpace: "nowrap",
                userSelect: "none",
                position: "relative",
              }}
              title={renaming === i ? undefined : `${s.name}（右键重命名/删除）`}
            >
              {renaming === i ? (
                <input
                  autoFocus
                  value={renameValue}
                  onChange={(e) => setRenameValue(e.target.value)}
                  onBlur={() => commitRename(i)}
                  onKeyDown={(e) => {
                    if (e.key === "Enter") { e.preventDefault(); commitRename(i); }
                    else if (e.key === "Escape") { setRenaming(null); }
                  }}
                  onClick={(e) => e.stopPropagation()}
                  style={{ width: 80, fontSize: 12, padding: "1px 4px", border: "1px solid #0071e3", borderRadius: 3, outline: "none", background: "#fff", color: "#1d1d1f" }}
                />
              ) : (
                s.name
              )}
            </div>
          ))}
        </div>

        {tabMenu && (
          <ContextMenu
            x={tabMenu.x}
            y={tabMenu.y}
            onClose={() => setTabMenu(null)}
            items={[
              { label: "重命名", onClick: () => startRename(tabMenu.index) },
              { label: "删除", onClick: () => deleteSheet(tabMenu.index), disabled: model.sheets.length <= 1 },
            ]}
          />
        )}
      </div>
    );
  }
);

export default ExcelWorkbook;
