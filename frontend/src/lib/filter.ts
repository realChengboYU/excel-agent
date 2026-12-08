/**
 * Auto-filter helpers. The filter is a visual gray-out (does NOT hide/delete
 * rows, matching the reference): non-matching rows get a faded background.
 * Pure functions only; the grid keeps the active filter in local state.
 */

import type { Cell } from "./workbookModel";

export interface FilterValue {
  value: unknown;
  count: number;
}

/** Collect distinct values in a column with occurrence counts (null values dropped). */
export function collectUnique(rows: Cell[][], col: number): FilterValue[] {
  const map = new Map<string, { value: unknown; count: number }>();
  for (let r = 0; r < rows.length; r++) {
    const v = rows[r]?.[col]?.v;
    if (v == null || v === "") continue;
    const key = String(v);
    const e = map.get(key);
    if (e) e.count++;
    else map.set(key, { value: v, count: 1 });
  }
  return [...map.values()];
}

/** A filter criteria: a list of allowed cell tokens, or a search substring. */
export interface FilterCriteria {
  allowed: Set<string>;
  search: string;
}

/** Does a cell value pass the criteria (belongs to `allowed`, or matches search)? */
export function valueMatches(value: unknown, criteria: FilterCriteria): boolean {
  const s = value == null ? "" : String(value);
  if (criteria.allowed.size > 0 && !criteria.allowed.has(s)) return false;
  if (criteria.search && !s.toLowerCase().includes(criteria.search.toLowerCase())) return false;
  return true;
}
