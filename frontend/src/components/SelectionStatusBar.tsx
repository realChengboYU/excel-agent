/**
 * Bottom status bar. Shows the active cell ref; for a multi-cell selection it
 * shows the dimensions, non-empty count, numeric count, sum and average.
 */

export interface SelectionStats {
  rows: number;
  cols: number;
  count: number;
  nonEmpty: number;
  numeric: number;
  sum: number | null;
  avg: number | null;
}

interface Props {
  activeRef: string;
  stats: SelectionStats | null;
  state: string;
  sheetName?: string;
}

function fmtNum(n: number): string {
  const abs = Math.abs(n);
  if (abs >= 1e9) return `${(n / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${(n / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${(n / 1e3).toFixed(2)}K`;
  return Number.isInteger(n) ? String(n) : n.toFixed(2);
}

export default function SelectionStatusBar({ activeRef, stats, state, sheetName }: Props) {
  const chips: string[] = [];
  if (stats) {
    chips.push(`${stats.rows}行×${stats.cols}列`);
    chips.push(`${stats.count}单元格`);
    chips.push(`非空 ${stats.nonEmpty}`);
    if (stats.numeric > 0) {
      chips.push(`数字 ${stats.numeric}`);
      chips.push(`求和 ${stats.sum != null ? fmtNum(stats.sum) : "-"}`);
      chips.push(`均值 ${stats.avg != null ? fmtNum(stats.avg) : "-"}`);
    }
  }
  return (
    <div className="selection-statusbar">
      <span>{state}</span>
      {sheetName ? <span>工作表: {sheetName}</span> : null}
      <span>活动单元格: <span className="sb-strong">{activeRef}</span></span>
      {chips.map((c, i) => (
        <span key={i}>{c}</span>
      ))}
    </div>
  );
}
