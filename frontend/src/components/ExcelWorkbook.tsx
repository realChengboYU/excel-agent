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

import { forwardRef, useEffect, useImperativeHandle, useRef } from "react";
import { createUniver } from "@univerjs/presets";
import type { FUniver, IDisposable } from "@univerjs/presets";
import { LocaleType } from "@univerjs/presets";
import { UniverSheetsCorePreset } from "@univerjs/preset-sheets-core";
import { UniverSheetsSortPreset } from "@univerjs/preset-sheets-sort";
import { UniverSheetsFilterPreset } from "@univerjs/preset-sheets-filter";
import { UniverSheetsFindReplacePreset } from "@univerjs/preset-sheets-find-replace";
import SheetsCoreZhCN from "@univerjs/preset-sheets-core/locales/zh-CN";

import type { WorkbookModel } from "../lib/workbookModel";
import { modelToUniver, univerToModel } from "../lib/workbookAdapter";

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

      const { univer, univerAPI } = createUniver({
        locale: LocaleType.ZH_CN,
        locales: { [LocaleType.ZH_CN]: SheetsCoreZhCN },
        presets: [
          UniverSheetsCorePreset({ container, sheets: { enableFillHandle: true } }),
          UniverSheetsSortPreset(),
          UniverSheetsFilterPreset(),
          UniverSheetsFindReplacePreset(),
        ],
      });

      // Create the workbook from the model we were mounted with.
      apiRef.current = univerAPI;
      univerAPI.createWorkbook(modelToUniver(modelRef.current));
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

      const disposables: IDisposable[] = [
        univerAPI.addEvent(univerAPI.Event.SheetValueChanged, rebuild),
        univerAPI.addEvent(univerAPI.Event.ActiveSheetChanged, rebuild),
        univerAPI.addEvent(univerAPI.Event.SheetCreated, rebuild),
        univerAPI.addEvent(univerAPI.Event.SheetDeleted, rebuild),
        univerAPI.addEvent(univerAPI.Event.SheetNameChanged, rebuild),
      ];

      return () => {
        for (const d of disposables) d?.dispose?.();
        univer.dispose();
        apiRef.current = null;
      };
      // eslint-disable-next-line react-hooks/exhaustive-deps
    }, []);

    useImperativeHandle(
      ref,
      () => ({
        applyModel(m: WorkbookModel) {
          const api = apiRef.current;
          if (!api) return;
          const wb = api.getActiveWorkbook();
          if (wb) api.disposeUnit(wb.getId());
          api.createWorkbook(modelToUniver(m));
        },
      }),
      []
    );

    return (
      <div className="excel-workbook">
        <div ref={containerRef} className="excel-workbook-container" />
      </div>
    );
  }
);

export default ExcelWorkbook;
