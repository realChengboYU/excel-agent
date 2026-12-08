import { colToIndex } from "./a1";

/**
 * Pure chart-data builder.
 *
 * Given a raw 2D grid of cell values and a chart spec, extracts the aligned
 * `labels` (string form of each x value) and `series` (finite numeric y
 * values). Rows whose y value is not a finite number are skipped, and the
 * result is empty when either column is out of range of the grid. This module
 * has no DOM or chart-library dependency.
 */

/** A chart spec describing which columns to plot. */
export interface ChartSpec {
  chart_type: "bar" | "line" | "pie";
  x_col: string;
  y_col: string;
}

/** Aligned chart data: one label and one numeric value per plotted point. */
export interface ChartData {
  labels: string[];
  series: number[];
}

/**
 * Build `{ labels, series }` from a raw grid (`rows[r][c]` = raw value) and a
 * spec whose `x_col`/`y_col` are column letters (e.g. 'A', 'AA', converted
 * via `colToIndex`). Returns empty arrays when a column is invalid or out of
 * range, and drops any row whose y value is not a finite number.
 */
export function buildChartData(rows: unknown[][], spec: ChartSpec): ChartData {
  const xIdx = colToIndex(spec.x_col);
  const yIdx = colToIndex(spec.y_col);
  if (xIdx === null || yIdx === null) return { labels: [], series: [] };

  const labels: string[] = [];
  const series: number[] = [];

  for (const row of rows) {
    if (!Array.isArray(row)) continue;
    if (xIdx >= row.length || yIdx >= row.length) continue;
    const y = row[yIdx];
    if (typeof y !== "number" || !Number.isFinite(y)) continue;
    labels.push(String(row[xIdx]));
    series.push(y);
  }

  return { labels, series };
}
