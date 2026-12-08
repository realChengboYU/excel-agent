/**
 * Pure workbook snapshot + agent-action helpers for the LangGraph streaming
 * path.
 *
 * This module is deliberately tiny and side-effect free: no DOM, no network,
 * no Univer. It builds the snapshot that ChatPanel passes through
 * `runtime.thread.composer.setRunConfig({ custom: { table: snapshot } })` and
 * maps the backend tool-call names (Task 6) into the frontend `AgentAction`
 * union. The non-streaming `/api/agent` path (`sendAgentMessage`/`postAgent`)
 * was superseded and is removed by Task 8; this file no longer exports either.
 */

import type { AgentAction, WorkbookModel } from "./workbookModel";

/** Cap the number of sample rows sent per sheet in the snapshot. */
const SAMPLE_ROWS_CAP = 5;
/** Cap the body rows sent per sheet so `get_sheet_data` can read real data without bloating runConfig. */
const SNAPSHOT_ROWS_CAP = 200;
/** Cap the columns emitted per row in the snapshot body. */
const SNAPSHOT_COLS_CAP = 50;

/** A single sheet's snapshot sent to the agent (nested under `config.configurable.table`). */
export interface AgentSheetSnapshot {
  name: string;
  header: string[];
  sample_rows: unknown[][];
  total_rows: number;
  /** Body rows (cell values) capped at `SNAPSHOT_ROWS_CAP` x `SNAPSHOT_COLS_CAP`, for read tools. */
  rows: unknown[][];
}

/** The whole workbook snapshot shape the `setRunConfig` `custom.table` payload nests under. */
export interface AgentSnapshot {
  sheets: AgentSheetSnapshot[];
  active_sheet: number;
}

/**
 * Build the workbook snapshot from a `WorkbookModel`.
 *
 * `header` is the sheet's first row (as strings). `sample_rows` are the data
 * rows after the header, capped at `SAMPLE_ROWS_CAP`. `total_rows` is the full
 * row count. The returned `{ sheets }` object is sent verbatim as
 * `custom.table`, so the backend sees `config.configurable.table.sheets`.
 */
export function buildAgentSnapshot(model: WorkbookModel): AgentSnapshot {
  return {
    active_sheet: model.activeSheet,
    sheets: model.sheets.map((sheet) => {
      const rows = sheet.rows;
      const header = (rows[0] ?? []).map((cell) => String(cell?.v ?? ""));
      const sample_rows = rows
        .slice(1, 1 + SAMPLE_ROWS_CAP)
        .map((row) => row.map((cell) => cell?.v ?? null));
      const body = rows
        .slice(0, SNAPSHOT_ROWS_CAP)
        .map((row) => row.slice(0, SNAPSHOT_COLS_CAP).map((cell) => cell?.v ?? null));
      return {
        name: sheet.name,
        header,
        sample_rows,
        total_rows: rows.length,
        rows: body,
      };
    }),
  };
}

/**
 * Map a backend tool-call name + args to a frontend `AgentAction`.
 *
 * The backend tool catalog (Task on agent tools) is `edit_cell`, `add_row`,
 * `delete_row`, `sort_range`, `filter`, `set_range`, `clear_cells`, `add_column`,
 * `delete_column`, `format_cells`, `set_formula`, `create_sheet`, `activate_sheet`,
 * `rename_sheet`, `duplicate_sheet`, `delete_sheet`, plus the read-only
 * `get_sheet_data` (which is a read and therefore maps to `null` — it never
 * mutates the workbook). An unknown tool name also returns `null`. `direction`
 * defaults to `"asc"`.
 */
export function normalizeAgentAction(
  name: string,
  args: Record<string, unknown>
): AgentAction | null {
  switch (name) {
    case "edit_cell":
      return {
        type: "edit_cell",
        sheet: args.sheet as number | string,
        cell: String(args.cell ?? ""),
        value: args.value,
      };
    case "set_range":
      return {
        type: "set_range",
        sheet: args.sheet as number | string,
        start: String(args.start ?? ""),
        data: Array.isArray(args.data) ? (args.data as unknown[][]) : [],
      };
    case "clear_cells":
      return {
        type: "clear_cells",
        sheet: args.sheet as number | string,
        range: String(args.range ?? ""),
      };
    case "add_row":
      return {
        type: "add_row",
        sheet: args.sheet as number | string,
        at: Number(args.at),
        values: Array.isArray(args.values) ? (args.values as unknown[]) : [],
      };
    case "add_column":
      return {
        type: "add_column",
        sheet: args.sheet as number | string,
        at: String(args.at ?? ""),
        values: Array.isArray(args.values) ? (args.values as unknown[]) : null,
      };
    case "delete_row":
      return {
        type: "delete_row",
        sheet: args.sheet as number | string,
        row: Number(args.row),
      };
    case "delete_column":
      return {
        type: "delete_column",
        sheet: args.sheet as number | string,
        col: String(args.col ?? ""),
      };
    case "sort_range":
      return {
        type: "sort_range",
        sheet: args.sheet as number | string,
        range: String(args.range ?? ""),
        column: String(args.column ?? ""),
        direction: args.direction === "desc" ? "desc" : "asc",
      };
    case "filter":
      return {
        type: "filter",
        sheet: args.sheet as number | string,
        range: String(args.range ?? ""),
        column: String(args.column ?? ""),
        value: args.value,
      };
    case "format_cells":
      return {
        type: "format_cells",
        sheet: args.sheet as number | string,
        range: String(args.range ?? ""),
        format:
          args.format && typeof args.format === "object"
            ? (args.format as Record<string, unknown>)
            : {},
      };
    case "set_formula":
      return {
        type: "set_formula",
        sheet: args.sheet as number | string,
        cell: String(args.cell ?? ""),
        formula: String(args.formula ?? ""),
      };
    case "create_sheet":
      return { type: "create_sheet", name: String(args.name ?? "") };
    case "activate_sheet":
      return { type: "activate_sheet", sheet: args.sheet as number | string };
    case "rename_sheet":
      return {
        type: "rename_sheet",
        sheet: args.sheet as number | string,
        name: String(args.name ?? ""),
      };
    case "duplicate_sheet":
      return {
        type: "duplicate_sheet",
        sheet: args.sheet as number | string,
        newName: args.new_name != null ? String(args.new_name) : undefined,
      };
    case "delete_sheet":
      return { type: "delete_sheet", sheet: args.sheet as number | string };
    default:
      return null;
  }
}
