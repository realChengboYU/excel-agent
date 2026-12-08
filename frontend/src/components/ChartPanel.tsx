import { buildChartData, type ChartSpec } from "@/lib/chart";

const COLORS = ["#4f8cff", "#38b26f", "#f2a93b", "#e26a6a", "#9b6bd6"];

/**
 * Presentational, dependency-free chart panel.
 *
 * Takes a raw `rows` grid and a `ChartSpec`, builds chart data via
 * `buildChartData`, and renders a small inline SVG for bar / line / pie. When
 * there is no numeric data it renders a "no numeric data" placeholder and
 * never throws.
 */
export function ChartPanel({ rows, spec }: { rows: unknown[][]; spec: ChartSpec }) {
  const { labels, series } = buildChartData(rows, spec);

  if (series.length === 0) {
    return <div className="chart-panel-empty">no numeric data</div>;
  }

  const width = 420;
  const height = 260;
  const pad = 36;
  const innerW = width - pad * 2;
  const innerH = height - pad * 2;

  return (
    <svg
      className="chart-panel"
      width={width}
      height={height}
      role="img"
      aria-label={`${spec.chart_type} chart`}
      viewBox={`0 0 ${width} ${height}`}
    >
      {spec.chart_type === "bar" && renderBars(series, pad, innerW, innerH, height)}
      {spec.chart_type === "line" && renderLine(series, pad, innerW, innerH, height)}
      {spec.chart_type === "pie" && renderPie(series, pad, innerW, innerH, width, height)}
      {renderAxis(series, pad, innerW, innerH, height)}
    </svg>
  );
}

function maxMagnitude(values: number[]): number {
  return Math.max(...values.map((v) => Math.abs(v)), 0) || 1;
}

function renderAxis(series: number[], pad: number, innerW: number, innerH: number, height: number) {
  const top = pad;
  const bottom = height - pad;
  const textY = height - pad + 14;
  return (
    <g>
      <line x1={pad} y1={bottom} x2={pad + innerW} y2={bottom} stroke="#cbd5e1" />
      <line x1={pad} y1={top} x2={pad} y2={bottom} stroke="#cbd5e1" />
      <text x={pad} y={textY} fill="#64748b" fontSize={10} textAnchor="start">
        0
      </text>
      <text x={pad} y={pad} fill="#64748b" fontSize={10} textAnchor="start">
        {maxMagnitude(series)}
      </text>
    </g>
  );
}

function renderBars(series: number[], pad: number, innerW: number, innerH: number, height: number) {
  const base = height - pad;
  const max = maxMagnitude(series);
  const barSlot = innerW / series.length;
  const barW = Math.max(2, barSlot * 0.7);
  return (
    <g>
      {series.map((v, i) => {
        const h = (Math.abs(v) / max) * innerH;
        const x = pad + i * barSlot + (barSlot - barW) / 2;
        return (
          <rect
            key={i}
            x={x}
            y={base - h}
            width={barW}
            height={h}
            fill={COLORS[i % COLORS.length]}
          />
        );
      })}
    </g>
  );
}

function renderLine(series: number[], pad: number, innerW: number, innerH: number, height: number) {
  const max = maxMagnitude(series);
  const base = height - pad;
  const stepX = series.length > 1 ? innerW / (series.length - 1) : 0;
  const points = series
    .map((v, i) => {
      const x = series.length > 1 ? pad + i * stepX : pad + innerW / 2;
      const y = base - (Math.abs(v) / max) * innerH;
      return `${x},${y}`;
    })
    .join(" ");
  return (
    <g>
      <polyline points={points} fill="none" stroke={COLORS[0]} strokeWidth={2} />
      {series.map((v, i) => {
        const x = series.length > 1 ? pad + i * stepX : pad + innerW / 2;
        const y = base - (Math.abs(v) / max) * innerH;
        return <circle key={i} cx={x} cy={y} r={3} fill={COLORS[0]} />;
      })}
    </g>
  );
}

function renderPie(
  series: number[],
  _pad: number,
  _innerW: number,
  _innerH: number,
  width: number,
  height: number
) {
  const total = series.reduce((a, b) => a + b, 0) || 1;
  const cx = width / 2;
  const cy = height / 2;
  const r = Math.min(width, height) / 2 - 16;
  let start = -Math.PI / 2;
  const slices = series.map((v, i) => {
    const frac = v / total;
    const end = start + frac * 2 * Math.PI;
    const largeArc = frac > 0.5 ? 1 : 0;
    const x1 = cx + r * Math.cos(start);
    const y1 = cy + r * Math.sin(start);
    const x2 = cx + r * Math.cos(end);
    const y2 = cy + r * Math.sin(end);
    const d = `M ${cx} ${cy} L ${x1} ${y1} A ${r} ${r} 0 ${largeArc} 1 ${x2} ${y2} Z`;
    start = end;
    return <path key={i} d={d} fill={COLORS[i % COLORS.length]} />;
  });
  return <g>{slices}</g>;
}
