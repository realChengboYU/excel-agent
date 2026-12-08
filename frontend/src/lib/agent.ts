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

/** A single sheet's snapshot sent to the agent (nested under `config.configurable.table`). */
export interface AgentSheetSnapshot {
  name: string;
  header: string[];
  sample_rows: unknown[][];
  total_rows: number;
}

/** The whole workbook snapshot shape the `setRunConfig` `custom.table` payload nests under. */
export interface AgentSnapshot {
  sheets: AgentSheetSnapshot[];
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
    sheets: model.sheets.map((sheet) => {
      const rows = sheet.rows;
      const header = (rows[0] ?? []).map((cell) => String(cell?.v ?? ""));
      const sample_rows = rows
        .slice(1, 1 + SAMPLE_ROWS_CAP)
        .map((row) => row.map((cell) => cell?.v ?? null));
      return {
        name: sheet.name,
        header,
        sample_rows,
        total_rows: rows.length,
      };
    }),
  };
}

/**
 * Map a backend tool-call name + args to a frontend `AgentAction`.
 *
 * The five backend tools (Task 6) are `edit_cell`, `add_row`, `delete_row`,
 * `sort_range` and `filter`. An unknown tool name returns `null`. `direction`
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
    case "add_row":
      return {
        type: "add_row",
        sheet: args.sheet as number | string,
        at: Number(args.at),
        values: Array.isArray(args.values) ? (args.values as unknown[]) : [],
      };
    case "delete_row":
      return {
        type: "delete_row",
        sheet: args.sheet as number | string,
        row: Number(args.row),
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
    default:
      return null;
  }
}
