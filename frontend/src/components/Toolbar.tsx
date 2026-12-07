/**
 * Top toolbar for the Excel workbook.
 *
 * Buttons: 导入 / 导出 xlsx / 导出 csv / 撤销 / 重做 / 查找替换 / 自动适应行高.
 *
 * Import splits by file extension:
 *   - `.xlsx,.xlsm,.xlsb,.xls`  -> `importFile` (ExcelJS round-trip + validation report)
 *   - `.csv`                    -> `importCsv` (POSTs to the backend `/api/csv/import`
 *                                for custom delimiter/encoding), then wraps the returned
 *                                rows into a one-sheet `WorkbookModel`.
 * On success it pushes the model into the grid through the `ExcelWorkbook` handle's
 * `applyModel` (which rebuilds the Univer workbook and re-syncs the model via
 * `onModelChange`), and opens the validation report via `onImport`.
 *
 * Undo/redo/find-replace/auto-fit act on the live `univerApi` facade only. There is no
 * facade method to auto-fit column widths (that is UI/context-menu only in Univer), so we
 * expose a row auto-fit button and note that column auto-fit stays a Univer UI action.
 */

import { useRef, useState, type ChangeEvent } from "react";
import type { FUniver } from "@univerjs/presets";
import type { Row } from "../lib/table";
import type { Cell, WorkbookModel } from "../lib/workbookModel";
import type { ExcelWorkbookHandle } from "./ExcelWorkbook";
import {
  importFile,
  exportXlsx,
  exportCsv,
  type ValidationReport,
} from "../lib/fileIo";
import { importCsv } from "../lib/csv";

const ACCEPT = ".xlsx,.xlsm,.xlsb,.xls,.csv";
/** Find+replace dialog command id registered by `@univerjs/find-replace`. */
const FIND_REPLACE_COMMAND = "ui.operation.open-replace-dialog";

interface ToolbarProps {
  model: WorkbookModel;
  univerRef: React.RefObject<ExcelWorkbookHandle | null>;
  univerApi: FUniver | null;
  onImport: (report: ValidationReport) => void;
}

/** Wrap backend CSV rows ({ columns, rows }) into a single-sheet model. */
function csvToModel(columns: string[], rows: Row[], sheetName = "Sheet1"): WorkbookModel {
  const header: Cell[] = columns.map((c) => ({ v: c }));
  const dataRows: Cell[][] = rows.map((row) =>
    columns.map((c) => ({ v: (row[c] ?? null) as unknown }))
  );
  return { sheets: [{ name: sheetName, rows: [header, ...dataRows] }], activeSheet: 0 };
}

/** A CSV import has no round-trip reference workbook, so we expect no mismatches. */
function csvReport(model: WorkbookModel): ValidationReport {
  return {
    sheetNamesMatch: true,
    perSheet: model.sheets.map((s) => ({ name: s.name, rows: s.rows.length, mismatches: [] })),
  };
}

/** Trigger a client-side text download from a string (used for CSV export). */
function downloadText(filename: string, text: string, mime = "text/csv;charset=utf-8"): void {
  const blob = new Blob([text], { type: mime });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

export default function Toolbar({ model, univerRef, univerApi, onImport }: ToolbarProps) {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const handlePickFile = () => fileInputRef.current?.click();

  const handleFileChange = async (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = "";
    if (!file) return;
    setBusy(true);
    setError(null);
    try {
      const name = file.name.toLowerCase();
      let report: ValidationReport;
      let next: WorkbookModel;
      if (name.endsWith(".csv")) {
        const { columns, rows } = await importCsv(file, {
          delimiter: ",",
          encoding: "utf-8",
          has_header: true,
        });
        next = csvToModel(columns, rows);
        report = csvReport(next);
      } else {
        const res = await importFile(file);
        next = res.model;
        report = res.report;
      }
      univerRef.current?.applyModel(next);
      onImport(report);
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setBusy(false);
    }
  };

  const handleExportXlsx = async () => {
    try {
      await exportXlsx(model);
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    }
  };

  const handleExportCsv = () => {
    try {
      const sheet = model.sheets[model.activeSheet];
      const text = exportCsv(model);
      downloadText(`${sheet?.name ?? "workbook"}.csv`, text);
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    }
  };

  const handleUndo = () => {
    void univerApi?.undo();
  };
  const handleRedo = () => {
    void univerApi?.redo();
  };
  const handleFindReplace = () => {
    if (!univerApi) return;
    void univerApi
      .executeCommand(FIND_REPLACE_COMMAND)
      .catch((err) => setError(err instanceof Error ? err.message : String(err)));
  };
  const handleAutoFitRow = () => {
    try {
      const wb = univerApi?.getActiveWorkbook();
      const ws = wb?.getActiveSheet();
      if (!ws) return;
      const sheet = model.sheets[model.activeSheet];
      const rowCount = sheet?.rows.length ?? 0;
      for (let r = 0; r < rowCount; r++) {
        ws.autoFitRow(r);
      }
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
    }
  };

  return (
    <div className="toolbar">
      <div className="toolbar-group">
        <button
          type="button"
          className="toolbar-button"
          onClick={handlePickFile}
          disabled={busy}
        >
          {busy ? "导入中…" : "导入"}
        </button>
        <input
          ref={fileInputRef}
          type="file"
          accept={ACCEPT}
          onChange={handleFileChange}
          className="toolbar-file-input"
        />
        <button type="button" className="toolbar-button" onClick={handleExportXlsx}>
          导出 xlsx
        </button>
        <button type="button" className="toolbar-button" onClick={handleExportCsv}>
          导出 csv
        </button>
      </div>
      <span className="toolbar-divider" aria-hidden="true" />
      <div className="toolbar-group">
        <button type="button" className="toolbar-button" onClick={handleUndo}>
          撤销
        </button>
        <button type="button" className="toolbar-button" onClick={handleRedo}>
          重做
        </button>
        <button type="button" className="toolbar-button" onClick={handleFindReplace}>
          查找替换
        </button>
        <button type="button" className="toolbar-button" onClick={handleAutoFitRow}>
          自动适应行高
        </button>
      </div>
      {error ? (
        <span className="toolbar-error" role="alert">
          {error}
        </span>
      ) : null}
    </div>
  );
}
