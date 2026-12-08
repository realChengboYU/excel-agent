/**
 * Number / date formatting for cell display.
 *
 * The model stores OOXML `numFmt` strings (e.g. "0%", "0.00_", "#,##0",
 * "yyyy-m-d"). The grid renders raw values; this module formats them so that
 * a displayed `0.02` becomes `2%` and `2` becomes `2.00`, matching the source
 * file.
 */

function countDecimals(fmt: string): number {
  const m = /\.(0+|#+)/.exec(fmt);
  return m ? m[1].length : 0;
}

function formatDate(d: Date, fmt: string): string {
  const y = d.getFullYear();
  const mo = d.getMonth() + 1;
  const da = d.getDate();
  const h = d.getHours();
  const mi = d.getMinutes();
  const pad = (n: number) => String(n).padStart(2, "0");
  const lower = fmt.toLowerCase();
  const hasTime = /[hs]/.test(lower);
  const hasDate = /[ymd]/.test(lower);
  if (hasDate && hasTime) {
    const hasH = lower.includes("h") || lower.includes("hh");
    const hasM = lower.includes("mm") && !/m月/.test(fmt);
    let s = `${pad(mo)}-${pad(da)}`;
    if (lower.includes("yyyy")) s = `${y}-${pad(mo)}-${pad(da)}`;
    else if (lower.includes("yy")) s = `${String(y).slice(-2)}-${pad(mo)}-${pad(da)}`;
    const time = `${hasH ? pad(h) : ""}${hasH && hasM ? ":" : ""}${hasM ? pad(mi) : ""}`;
    return (s + " " + time).trim();
  }
  if (hasDate) {
    // 中文日期
    if (fmt.includes("月")) return `${mo}月${da}日`;
    const sep = fmt.includes("/") ? "/" : "-";
    if (lower.includes("yyyy")) return `${y}${sep}${pad(mo)}${sep}${pad(da)}`;
    if (lower.includes("yy")) return `${String(y).slice(-2)}${sep}${pad(mo)}${sep}${pad(da)}`;
    return `${pad(mo)}${sep}${pad(da)}${sep}${y}`;
  }
  if (hasTime) {
    const hasH = lower.includes("h") || lower.includes("hh");
    const hasM = lower.includes("mm");
    const t = `${hasH ? pad(h) : ""}${hasH && hasM ? ":" : ""}${hasM ? pad(mi) : ""}`;
    return t.trim() || d.toLocaleTimeString();
  }
  return d.toLocaleDateString("zh-CN");
}

/** Format a cell value according to an OOXML `numFmt`, falling back to the raw value. */
export function formatCellValue(value: unknown, numFmt?: string): string {
  if (value == null) return "";
  const str = String(value);
  if (!numFmt) return str;
  const fmt = numFmt.trim();
  if (fmt === "" || fmt.toLowerCase() === "general" || fmt === "@") return str;
  if (fmt.endsWith("_")) fmt; // no-op (kept for readability)
  const num = typeof value === "number" ? value : Number(str);
  if (isNaN(num)) return str;
  const lower = fmt.toLowerCase();

  // Date-time formats (best effort).
  if (/[ymd]/.test(lower) || /[hs]/.test(lower)) {
    const d = value instanceof Date ? value : new Date(num);
    if (!isNaN(d.getTime())) return formatDate(d, fmt);
  }

  // Percent: multiply by 100 and append %.
  if (lower.includes("%")) {
    const dec = countDecimals(fmt);
    return (num * 100).toFixed(dec) + "%";
  }

  const posSection = fmt.split(";")[0];
  const dec = countDecimals(posSection);
  const sym = posSection.match(/[¥￥$€£]/)?.[0] ?? "";
  const thousands = /#,##/.test(posSection);

  let out: string;
  if (thousands) {
    out = num.toLocaleString("en-US", { minimumFractionDigits: dec, maximumFractionDigits: dec });
  } else if (dec > 0) {
    out = num.toFixed(dec);
  } else {
    out = String(Math.round(num));
  }
  return sym + out;
}
