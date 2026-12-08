import type { WorkbookModel } from "./workbookModel";
import { applyAgentActions, type AgentAction } from "./workbookModel";

/** A collection of open workbooks plus the active index (multi-workbook). */
export interface WorkbookCollection {
  workbooks: WorkbookModel[];
  active: number;
}

export function newCollection(initial: WorkbookModel): WorkbookCollection {
  return { workbooks: [initial], active: 0 };
}

export function switchWorkbook(c: WorkbookCollection, index: number): WorkbookCollection {
  if (index < 0 || index >= c.workbooks.length) return c;
  return { ...c, active: index };
}

export function addWorkbook(c: WorkbookCollection, wb: WorkbookModel): WorkbookCollection {
  return { ...c, workbooks: [...c.workbooks, wb] };
}

/** Apply agent actions to the active workbook only; others are untouched. */
export function applyToActive(
  c: WorkbookCollection,
  actions: AgentAction[]
): { collection: WorkbookCollection; applied: number; skipped: number; changedCells: string[] } {
  const activeModel = { ...c.workbooks[c.active] };
  const result = applyAgentActions(activeModel, actions);
  const workbooks = c.workbooks.map((w, i) => (i === c.active ? activeModel : w));
  return { collection: { ...c, workbooks }, applied: result.applied, skipped: result.skipped, changedCells: result.changedCells };
}
