/**
 * Univer-based Excel grid component.
 *
 * Mounts a Univer instance into a DOM container, creates a workbook from a
 * `WorkbookModel`, and keeps the model in sync with the grid:
 *   - `onReady(univerAPI)` exposes the live facade for the agent.
 *   - `onModelChange(next)` is fired on every edit / sheet / active-sheet
 *     change with the rebuilt `WorkbookModel`.
 *   - a `ref`-based imperative handle (`applyModel(model)`) lets the agent push
 *     a new workbook in one call.
 *
 * The formula engine runs on the main thread (`workerURL` deliberately omitted
 * — the default), so no `univer.worker.ts` is required unless Univer errors or
 * formulas stop recalculating.
 */

import { forwardRef, useEffect, useImperativeHandle, useRef, useState } from "react";
import { createUniver } from "@univerjs/presets";
import type { FUniver, IDisposable } from "@univerjs/presets";
import { LocaleType } from "@univerjs/presets";
import { UniverSheetsCorePreset } from "@univerjs/preset-sheets-core";
import { UniverSheetsSortPreset } from "@univerjs/preset-sheets-sort";
import { UniverSheetsFilterPreset } from "@univerjs/preset-sheets-filter";
import { UniverSheetsFindReplacePreset } from "@univerjs/preset-sheets-find-replace";
import SheetsCoreZhCN from "@univerjs/preset-sheets-core/locales/zh-CN";

import type { WorkbookModel } from "../lib/workbookModel";
import { modelToUniver, univerToModel, charWidthToPx, rowHeightToPx } from "../lib/workbookAdapter";

/**
 * Explicitly apply imported column widths / row heights onto a freshly created
 * Univer workbook. `createWorkbook(snapshot)` does not always honour
 * `columnData`/`rowData`, so imported columns stay narrow (`##`) and rows
 * auto-grow/clip (Task 12 root cause #2). This walks the live FWorksheet
 * facade (index-aligned with `model.sheets`) and forces the model's width/height
 * map using `setColumnWidths` (0-based column) and `setRowHeightsForced`
 * (0-based row, prevents auto-grow). Wrapped in try/catch so a layout failure
 * never blanks the grid.
 */
function applyLayout(api: FUniver, model: WorkbookModel): void {
  try {
    const fWorkbook = api.getActiveWorkbook();
    if (!fWorkbook) return;
    const sheets = fWorkbook.getSheets();
    const modelSheets = model.sheets;
    sheets.forEach((fWorksheet, index) => {
      const sheetModel = modelSheets[index];
      if (!sheetModel) return;
      const widths = sheetModel.columnWidths;
      if (widths) {
        for (const [col, w] of Object.entries(widths)) {
          // Model stores ExcelJS char width; Univer setColumnWidths wants px (Task 12b).
          fWorksheet.setColumnWidths(Number(col), 1, charWidthToPx(w));
        }
      }
      const heights = sheetModel.rowHeights;
      if (heights) {
        for (const [row, h] of Object.entries(heights)) {
          // Model stores ExcelJS pt; Univer setRowHeightsForced wants px (Task 12b).
          fWorksheet.setRowHeightsForced(Number(row), 1, rowHeightToPx(h));
        }
      }
    });
  } catch (err) {
    console.error("ExcelWorkbook: failed to apply imported column widths / row heights", err);
  }
}

export interface ExcelWorkbookHandle {
  /** Replace the workbook content with a new model (used to push agent actions). */
  applyModel: (model: WorkbookModel) => void;
}

export interface ExcelWorkbookProps {
  model: WorkbookModel;
  onReady?: (api: FUniver) => void;
  onModelChange?: (model: WorkbookModel) => void;
}

const ExcelWorkbook = forwardRef<ExcelWorkbookHandle, ExcelWorkbookProps>(
  function ExcelWorkbook({ model, onReady, onModelChange }, ref) {
    const containerRef = useRef<HTMLDivElement>(null);
    const apiRef = useRef<FUniver | null>(null);
    const [mountError, setMountError] = useState<string | null>(null);

    // Keep the latest model + callbacks in refs so the mount effect (which runs
    // once) always sees fresh values without re-creating the Univer instance.
    const modelRef = useRef(model);
    modelRef.current = model;
    const onReadyRef = useRef(onReady);
    onReadyRef.current = onReady;
    const onModelChangeRef = useRef(onModelChange);
    onModelChangeRef.current = onModelChange;

    useEffect(() => {
      const container = containerRef.current;
      if (!container) return;

      let univer: ReturnType<typeof createUniver>["univer"] | null = null;
      let disposables: IDisposable[] = [];

      try {
        const created = createUniver({
          locale: LocaleType.ZH_CN,
          locales: { [LocaleType.ZH_CN]: SheetsCoreZhCN },
          presets: [
            UniverSheetsCorePreset({ container, sheets: { enableFillHandle: true } }),
            UniverSheetsSortPreset(),
            UniverSheetsFilterPreset(),
            UniverSheetsFindReplacePreset(),
          ],
        });
        univer = created.univer;
        const { univerAPI } = created;

        // Create the workbook from the model we were mounted with.
        apiRef.current = univerAPI;
        univerAPI.createWorkbook(modelToUniver(modelRef.current));
        applyLayout(univerAPI, modelRef.current);
        onReadyRef.current?.(univerAPI);

        const rebuild = () => {
          try {
            const wb = univerAPI.getActiveWorkbook();
            if (!wb) return;
            const next = univerToModel(wb.save());
            const sheets = wb.getSheets();
            const active = wb.getActiveSheet();
            const activeIndex = sheets.findIndex((s) => s.getSheetId() === active?.getSheetId());
            next.activeSheet = Math.max(0, activeIndex);
            onModelChangeRef.current?.(next);
          } catch (err) {
            // Keep the grid alive even if a single rebuild fails.
            console.error("ExcelWorkbook: failed to rebuild model from Univer", err);
          }
        };

        disposables = [
          univerAPI.addEvent(univerAPI.Event.SheetValueChanged, rebuild),
          univerAPI.addEvent(univerAPI.Event.ActiveSheetChanged, rebuild),
          univerAPI.addEvent(univerAPI.Event.SheetCreated, rebuild),
          univerAPI.addEvent(univerAPI.Event.SheetDeleted, rebuild),
          univerAPI.addEvent(univerAPI.Event.SheetNameChanged, rebuild),
        ];

        return () => {
          for (const d of disposables) d?.dispose?.();
          univer?.dispose();
          apiRef.current = null;
        };
      } catch (err) {
        // Without an error boundary, an uncaught throw on mount would blank the
        // whole app. Surface a fallback state instead so the page stays alive.
        console.error("ExcelWorkbook: failed to initialize Univer", err);
        univer?.dispose();
        apiRef.current = null;
        setMountError(err instanceof Error ? err.message : String(err));
      }
      // eslint-disable-next-line react-hooks/exhaustive-deps
    }, []);

    useImperativeHandle(
      ref,
      () => ({
        applyModel(m: WorkbookModel) {
          const api = apiRef.current;
          if (!api) return;
          try {
            const wb = api.getActiveWorkbook();
            if (wb) api.disposeUnit(wb.getId());
            api.createWorkbook(modelToUniver(m));
            applyLayout(api, m);
          } catch (err) {
            // If createWorkbook throws after disposeUnit, the grid is left empty
            // without unwinding — surface the error instead of silently blanking.
            console.error("ExcelWorkbook: failed to apply model", err);
            setMountError(err instanceof Error ? err.message : String(err));
          }
        },
      }),
      []
    );

    if (mountError) {
      return (
        <div className="excel-workbook">
          <div role="alert" className="excel-workbook-error">
            Spreadsheet grid failed to load: {mountError}
          </div>
        </div>
      );
    }

    return (
      <div className="excel-workbook">
        <div ref={containerRef} className="excel-workbook-container" />
      </div>
    );
  }
);

export default ExcelWorkbook;
