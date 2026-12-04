import { computed, reactive } from "vue";

import {
  applyActionsToState,
  deriveVisible,
  type Filter,
  type Sort,
} from "./lib/actions";
import type { AgentAction, Column, Row } from "./lib/table";
import { SAMPLE_COLUMNS, SAMPLE_ROWS } from "./lib/table";

interface State {
  columns: Column[];
  allRows: Row[];
  filters: Filter[];
  sort: Sort;
}

const state = reactive<State>({
  columns: [...SAMPLE_COLUMNS],
  allRows: [...SAMPLE_ROWS],
  filters: [],
  sort: null,
});

export const columns = computed(() => state.columns);
export const allRows = computed(() => state.allRows);
export const visRows = computed(() =>
  deriveVisible({
    allRows: state.allRows,
    filters: state.filters,
    sort: state.sort,
  })
);

export function replaceData(newColumns: Column[], newRows: Row[], resetView = true) {
  state.columns = newColumns;
  state.allRows = newRows.map((r) => ({ ...r }));
  if (resetView) {
    state.filters = [];
    state.sort = null;
  }
}

/** Apply agent actions to the live table state. */
export function applyActions(actions: AgentAction[]) {
  return applyActionsToState(state, actions);
}

/** Apply a single host edit from the grid's editing feature. */
export function editCellByHost(rowId: string, column: string, value: unknown) {
  const row = state.allRows.find((r) => r.id === rowId);
  if (row) row[column] = value;
}

export function columnKeys(): string[] {
  return state.columns.map((c) => c.key);
}
