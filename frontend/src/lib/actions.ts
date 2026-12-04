import type { AgentAction, Row } from "./table";

export type Filter = { column: string; value: unknown };
export type Sort = { column: string; direction: "asc" | "desc" } | null;

export interface TableState {
  allRows: Row[];
  filters: Filter[];
  sort: Sort;
}

/**
 * Apply a batch of agent actions to a table state, mutating `allRows`,
 * `filters` and `sort`. Never throws: an action that references an unknown
 * row id or column is skipped and counted. Returns how many applied/skipped.
 */
export function applyActionsToState(
  state: TableState,
  actions: AgentAction[]
): { applied: number; skipped: number } {
  let applied = 0;
  let skipped = 0;
  for (const action of actions) {
    switch (action.type) {
      case "edit_cell": {
        const row = state.allRows.find((r) => r.id === action.rowId);
        if (row && action.column && action.column in row) {
          row[action.column] = action.value;
          applied++;
        } else {
          skipped++;
        }
        break;
      }
      case "add_row": {
        const id = (action.row?.id as string) || `row-${state.allRows.length + 1}`;
        state.allRows.push({ ...action.row, id } as Row);
        applied++;
        break;
      }
      case "delete_row": {
        const idx = state.allRows.findIndex((r) => r.id === action.rowId);
        if (idx >= 0) {
          state.allRows.splice(idx, 1);
          applied++;
        } else {
          skipped++;
        }
        break;
      }
      case "sort": {
        state.sort = { column: action.column, direction: action.direction || "asc" };
        applied++;
        break;
      }
      case "filter": {
        const existing = state.filters.find((f) => f.column === action.column);
        if (existing) existing.value = action.value;
        else state.filters.push({ column: action.column, value: action.value });
        applied++;
        break;
      }
      default:
        skipped++;
    }
  }
  return { applied, skipped };
}

/** Derive the visible rows: apply filters (AND of equality), then sort. */
export function deriveVisible(state: TableState): Row[] {
  let rows = [...state.allRows];
  for (const f of state.filters) {
    rows = rows.filter((r) => String(r[f.column]) === String(f.value));
  }
  if (state.sort) {
    const { column, direction } = state.sort;
    const dir = direction === "desc" ? -1 : 1;
    rows.sort((a, b) => {
      const av = a[column];
      const bv = b[column];
      if (av === bv) return 0;
      if (av == null) return 1;
      if (bv == null) return -1;
      if (typeof av === "number" && typeof bv === "number") return (av - bv) * dir;
      return String(av).localeCompare(String(bv)) * dir;
    });
  }
  return rows;
}
