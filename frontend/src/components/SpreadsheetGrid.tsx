/**
 * Hand-written virtualized spreadsheet grid.
 *
 * Replaces the Univer grid. Renders a sheet's cells as absolutely-positioned
 * divs, computing the visible window once via prefix-sum offsets + binary
 * search so only on-screen cells are painted. Consumes our rich `WorkbookModel`
 * directly (merges, styled cells with ColorRef fills / borders / alignment).
 *
 * Interactive surface (A 核心编辑闭环 + B 结构操作 + C 数据操作):
 *   - selection (single / range drag / row / col / whole sheet), keyboard nav
 *   - editing (double-click, F2, type-to-replace, Enter/Tab commit+move, F4)
 *   - clipboard (copy/cut/paste/clear), fill handle
 *   - insert/delete rows & cols, header double-click auto-fit
 *   - quick + multi-level sort, per-column auto-filter (gray-out), status bar
 */

import { useEffect, useMemo, useRef, useState, useCallback } from "react";
import type { Cell, WorkbookModel, SheetModel } from "../lib/workbookModel";
import { resolveColor, getFreeze } from "../lib/workbookModel";
import { parseMerges, findMergeAt, offsetPrefixSum, findVisibleStart, findVisibleEnd, colToLetter, DEFAULT_COL_PX, DEFAULT_ROW_PX } from "../lib/gridGeometry";
import { formatCellValue } from "../lib/numberFormat";
import { copyRange, pasteCells, clearRange, insertRows, insertCols, deleteRows, deleteCols } from "../lib/editOps";
import { applyFill } from "../lib/fill";
import { autofitColWidth, autofitRowHeight } from "../lib/autoFit";
import { quickSort } from "../lib/sort";
import { collectUnique, valueMatches, type FilterCriteria, type FilterValue } from "../lib/filter";
import AutoFilterDropdown from "./AutoFilterDropdown";
import SelectionStatusBar, { type SelectionStats } from "./SelectionStatusBar";
import ContextMenu, { type ContextMenuItem } from "./ContextMenu";
import { useWorkbook } from "../workbookStore";

const HEADER_W = 50;
const HEADER_H = 25;
const BUFFER = 3;
const TOTAL_COLS = 200;
const TOTAL_ROWS = 5000;
const GRID_LINE = "var(--border)";
const FILL_COLOR = "var(--accent)";

interface Props {
  model: WorkbookModel;
  onModelChange: (m: WorkbookModel) => void;
  onActiveCellChange?: (row: number, col: number) => void;
  onSelectionChange?: (sel: { activeRow: number; activeCol: number; startRow: number; startCol: number; endRow: number; endCol: number }) => void;
}

interface Selection {
  activeRow: number;
  activeCol: number;
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

function cellStyleInline(c: Cell | undefined): React.CSSProperties {
  const st: React.CSSProperties = {};
  if (!c) return st;
  const s = c.c;
  if (!s) return st;
  const bg = resolveColor(s.fill);
  if (bg) st.backgroundColor = bg;
  const fg = resolveColor(s.color);
  if (fg) st.color = fg;
  if (s.bold) st.fontWeight = "bold";
  if (s.italic) st.fontStyle = "italic";
  if (s.underline) st.textDecoration = "underline";
  if (s.fontSize) st.fontSize = `${s.fontSize}px`;
  if (s.align) st.textAlign = s.align === "justify" || s.align === "fill" ? "justify" : s.align === "centerContinuous" || s.align === "distributed" ? "center" : s.align;
  if (s.wrapText) {
    st.whiteSpace = "pre-wrap";
    st.wordBreak = "break-word";
  } else {
    st.whiteSpace = "nowrap";
    st.textOverflow = "ellipsis";
    st.overflow = "hidden";
  }
  if (s.valign) {
    st.display = "flex";
    st.alignItems = s.valign === "top" ? "flex-start" : s.valign === "bottom" ? "flex-end" : "center";
  }
  return st;
}

function borderStyleInline(c: Cell | undefined): React.CSSProperties {
  const b = c?.c?.border;
  if (!b) return {};
  const side = (name: "top" | "right" | "bottom" | "left"): string | undefined => {
    const s = b[name];
    if (!s?.style) return;
    const color = s.color ? resolveColor(s.color) ?? "#000" : "#000";
    const width = s.style === "medium" ? "2px" : s.style === "thick" ? "3px" : "1px";
    const line = s.style === "dashed" ? "dashed" : s.style === "dotted" ? "dotted" : "solid";
    return `${width} ${line} ${color}`;
  };
  const result: React.CSSProperties = {};
  const top = side("top");
  const right = side("right");
  const bottom = side("bottom");
  const left = side("left");
  if (top) result.borderTop = top;
  if (right) result.borderRight = right;
  if (bottom) result.borderBottom = bottom;
  if (left) result.borderLeft = left;
  return result;
}

function displayValue(c: Cell | undefined): string {
  if (!c) return "";
  const v = c.v;
  if (v == null) return "";
  if (typeof v === "number") {
    return c.c?.numFmt ? formatCellValue(v, c.c.numFmt) : String(v);
  }
  return String(v);
}

export default function SpreadsheetGrid({ model, onModelChange, onActiveCellChange, onSelectionChange }: Props) {
  const sheet: SheetModel | undefined = model.sheets[model.activeSheet];
  const activeIdx = model.activeSheet;
  const { undo, redo, canUndo, canRedo } = useWorkbook();
  const rows = useMemo(() => sheet?.rows ?? [], [sheet]);
  const merges = useMemo(() => parseMerges(sheet?.merges), [sheet]);

  const colWidths = sheet?.columnWidths;
  const rowHeights = sheet?.rowHeights;
  const colOffsets = useMemo(() => offsetPrefixSum(colWidths, TOTAL_COLS, DEFAULT_COL_PX), [colWidths]);
  const rowOffsets = useMemo(() => offsetPrefixSum(rowHeights, TOTAL_ROWS, DEFAULT_ROW_PX), [rowHeights]);
  const totalWidth = colOffsets[TOTAL_COLS] ?? 0;
  const totalHeight = rowOffsets[TOTAL_ROWS] ?? 0;

  const containerRef = useRef<HTMLDivElement>(null);
  const [scroll, setScroll] = useState({ left: 0, top: 0 });
  const [viewport, setViewport] = useState({ w: 800, h: 600 });

  const [sel, setSel] = useState<Selection>({ activeRow: 0, activeCol: 0, startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
  const [ctxMenu, setCtxMenu] = useState<{ x: number; y: number } | null>(null);
  const [editing, setEditing] = useState<{ row: number; col: number } | null>(null);
  const [editValue, setEditValue] = useState("");
  const [frame, setFrame] = useState<{ row: number; col: number; x: number; y: number; w: number; h: number } | null>(null);

  const [clipboard, setClipboard] = useState<Cell[][] | null>(null);
  const [cutFlag, setCutFlag] = useState(false);
  const [fillDst, setFillDst] = useState<{ startRow: number; startCol: number; endRow: number; endCol: number } | null>(null);
  const [filterState, setFilterState] = useState<{ col: number; criteria: FilterCriteria } | null>(null);
  const [filterPopup, setFilterPopup] = useState<{ col: number; x: number; y: number; unique: FilterValue[] } | null>(null);

  useEffect(() => {
    onActiveCellChange?.(sel.activeRow, sel.activeCol);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [sel.activeRow, sel.activeCol]);

  useEffect(() => {
    onSelectionChange?.(sel);
  }, [sel, onSelectionChange]);

  useEffect(() => {
    const el = containerRef.current;
    if (!el) return;
    const measure = () => setViewport({ w: el.clientWidth, h: el.clientHeight });
    measure();
    const ro = new ResizeObserver(measure);
    ro.observe(el);
    return () => ro.disconnect();
  }, []);

  // Auto-focus the grid so keyboard shortcuts (arrows, Ctrl+C/V/A, Tab…) work
  // immediately without requiring a prior click, and re-focus on sheet switch.
  useEffect(() => {
    containerRef.current?.focus();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [model.activeSheet]);

  // Recompute the visible window on scroll / size change.
  const vis = useMemo(() => {
    const vh = viewport.h - HEADER_H;
    const vw = viewport.w - HEADER_W;
    const cStart = findVisibleStart(colOffsets, scroll.left);
    const cEnd = findVisibleEnd(colOffsets, scroll.left, vw);
    const rStart = findVisibleStart(rowOffsets, scroll.top);
    const rEnd = findVisibleEnd(rowOffsets, scroll.top, vh);
    return {
      cStart: Math.max(0, cStart - BUFFER),
      cEnd: Math.min(TOTAL_COLS - 1, cEnd + BUFFER),
      rStart: Math.max(0, rStart - BUFFER),
      rEnd: Math.min(TOTAL_ROWS - 1, rEnd + BUFFER),
    };
  }, [colOffsets, rowOffsets, scroll, viewport]);

  const visibleCells = useMemo(() => {
    const out: { row: number; col: number; x: number; y: number; w: number; h: number; cell: Cell | undefined }[] = [];
    for (let r = vis.rStart; r <= vis.rEnd; r++) {
      const rowArr = rows[r];
      for (let c = vis.cStart; c <= vis.cEnd; c++) {
        const merge = findMergeAt(merges, r, c);
        if (merge) {
          if (r !== merge.startRow || c !== merge.startCol) continue;
          const x = colOffsets[c];
          const y = rowOffsets[r];
          const w = colOffsets[merge.endCol + 1] - x;
          const h = rowOffsets[merge.endRow + 1] - y;
          out.push({ row: r, col: c, x, y, w, h, cell: rowArr?.[c] });
          continue;
        }
        const cell = rowArr?.[c];
        if (!cell || (!cell.v && !cell.c)) continue;
        const x = colOffsets[c];
        const y = rowOffsets[r];
        const w = colOffsets[c + 1] - x;
        const h = rowOffsets[r + 1] - y;
        out.push({ row: r, col: c, x, y, w, h, cell });
      }
    }
    return out;
  }, [vis, rows, merges, colOffsets, rowOffsets]);

  const resolveCellFromPointer = useCallback((clientX: number, clientY: number): { row: number; col: number } | null => {
    const el = containerRef.current;
    if (!el) return null;
    const rect = el.getBoundingClientRect();
    const x = clientX - rect.left - HEADER_W + scroll.left;
    const y = clientY - rect.top - HEADER_H + scroll.top;
    if (x < 0 || y < 0) return null;
    let c = findVisibleStart(colOffsets, x);
    if (c >= TOTAL_COLS) c = TOTAL_COLS - 1;
    let r = findVisibleStart(rowOffsets, y);
    if (r >= TOTAL_ROWS) r = TOTAL_ROWS - 1;
    const anchor = findMergeAt(merges, r, c);
    return anchor ? { row: anchor.startRow, col: anchor.startCol } : { row: r, col: c };
  }, [colOffsets, rowOffsets, scroll, merges]);

  const startEditing = useCallback((row: number, col: number) => {
    if (row < 0 || col < 0) return;
    const m = findMergeAt(merges, row, col);
    const r = m?.startRow ?? row;
    const c = m?.startCol ?? col;
    const cell = rows[r]?.[c];
    setEditing({ row: r, col: c });
    setEditValue(cell?.v != null ? String(cell.v) : "");
  }, [merges, rows]);

  const commitEdit = useCallback(() => {
    if (!editing) return;
    const { row, col } = editing;
    if (row < 0 || col < 0) { setEditing(null); return; }
    const prev = rows[row]?.[col];
    let nextValue: unknown = editValue;
    if (editValue === "") {
      nextValue = "";
    } else if (typeof prev?.v === "number" && editValue.trim() !== "") {
      const parsed = Number(editValue);
      nextValue = Number.isFinite(parsed) ? parsed : editValue;
    }
    const next = {
      ...model,
      sheets: model.sheets.map((s, i) =>
        i === model.activeSheet
          ? {
              ...s,
              rows: s.rows.map((r2, rIdx) =>
                rIdx === row
                  ? r2.map((cc, cIdx) => (cIdx === col ? { ...(cc ?? { v: "" }), v: nextValue } : cc))
                  : r2
              ),
            }
          : s
      ),
    };
    onModelChange(next);
    setEditing(null);
  }, [editing, editValue, model, onModelChange, rows]);

  // ---- Selection helpers -----------------------------------------------------
  const selRange = useMemo(() => ({ startRow: Math.min(sel.startRow, sel.endRow), startCol: Math.min(sel.startCol, sel.endCol), endRow: Math.max(sel.startRow, sel.endRow), endCol: Math.max(sel.startCol, sel.endCol) }), [sel]);

  // Set the editing overlay frame; for a merged range it spans the whole merge.
  useEffect(() => {
    if (editing) {
      const m = findMergeAt(merges, editing.row, editing.col);
      const r = m ?? { startRow: editing.row, startCol: editing.col, endRow: editing.row, endCol: editing.col };
      const x = colOffsets[r.startCol];
      const y = rowOffsets[r.startRow];
      const w = colOffsets[r.endCol + 1] - x;
      const h = rowOffsets[r.endRow + 1] - y;
      setFrame({ row: editing.row, col: editing.col, x, y, w, h });
    } else {
      setFrame(null);
    }
  }, [editing, colOffsets, rowOffsets, merges]);


  const setActive = useCallback((row: number, col: number) => {
    setSel({ activeRow: row, activeCol: col, startRow: row, startCol: col, endRow: row, endCol: col });
  }, []);

  const scrollToCell = useCallback((row: number, col: number) => {
    const el = containerRef.current;
    if (!el) return;
    const x = colOffsets[col];
    const y = rowOffsets[row];
    const w = colOffsets[col + 1] - x;
    const h = rowOffsets[row + 1] - y;
    const vw = el.clientWidth - HEADER_W;
    const vh = el.clientHeight - HEADER_H;
    let left = el.scrollLeft;
    let top = el.scrollTop;
    if (x < left) left = x;
    else if (x + w > left + vw) left = x + w - vw;
    if (y < top) top = y;
    else if (y + h > top + vh) top = y + h - vh;
    el.scrollTo({ left, top });
  }, [colOffsets, rowOffsets]);

  // ---- Clipboard -------------------------------------------------------------
  const doCopy = useCallback(() => {
    const s = model.sheets[activeIdx];
    if (!s) return;
    setClipboard(copyRange(s, selRange));
    setCutFlag(false);
  }, [model, activeIdx, selRange]);

  const doCut = useCallback(() => {
    const s = model.sheets[activeIdx];
    if (!s) return;
    setClipboard(copyRange(s, selRange));
    setCutFlag(true);
    onModelChange(clearRange(model, activeIdx, selRange));
  }, [model, activeIdx, selRange, onModelChange]);

  const doPaste = useCallback(() => {
    if (clipboard && clipboard.length) {
      onModelChange(pasteCells(model, activeIdx, selRange.startRow, selRange.startCol, clipboard));
      setCutFlag(false);
      return;
    }
    // Fall back to the system clipboard as tab/newline text.
    navigator.clipboard?.readText().then((text) => {
      if (!text) return;
      const cells = text
        .replace(/\r/g, "")
        .split("\n")
        .filter((r) => r.length > 0 || text.endsWith("\n"))
        .map((line) => line.split("\t").map((v) => ({ v } as Cell)));
      if (cells.length) onModelChange(pasteCells(model, activeIdx, selRange.startRow, selRange.startCol, cells));
    });
  }, [clipboard, model, activeIdx, selRange, onModelChange]);

  const doClear = useCallback(() => {
    onModelChange(clearRange(model, activeIdx, selRange));
  }, [model, activeIdx, selRange, onModelChange]);

  // ---- Row / col insertion & deletion ---------------------------------------
  // ---- Filter ----------------------------------------------------------------
  const applyFilter = useCallback((col: number, criteria: FilterCriteria) => {
    setFilterState({ col, criteria });
  }, []);

  const clearFilter = useCallback(() => setFilterState(null), []);

  const isFilteredOut = useCallback((row: number, c: number): boolean => {
    if (!filterState) return false;
    // Only the filter column drives the gray-out (checked per row).
    if (c !== filterState.col) return false;
    const v = rows[row]?.[filterState.col]?.v;
    return !valueMatches(v, filterState.criteria);
  }, [filterState, rows]);

  // ---- Mouse -------------------------------------------------------------
  const handleGridMouseDown = useCallback((e: React.MouseEvent) => {
    containerRef.current?.focus();
    const cell = resolveCellFromPointer(e.clientX, e.clientY);
    if (!cell) return;
    setSel({ activeRow: cell.row, activeCol: cell.col, startRow: cell.row, startCol: cell.col, endRow: cell.row, endCol: cell.col });
    onActiveCellChange?.(cell.row, cell.col);
    const onMove = (ev: MouseEvent) => {
      const c = resolveCellFromPointer(ev.clientX, ev.clientY);
      if (!c) return;
      setSel((prev) => ({ ...prev, endRow: c.row, endCol: c.col }));
    };
    const onUp = () => {
      window.removeEventListener("mousemove", onMove);
      window.removeEventListener("mouseup", onUp);
    };
    window.addEventListener("mousemove", onMove);
    window.addEventListener("mouseup", onUp);
  }, [resolveCellFromPointer]);

  const handleGridDoubleClick = useCallback((e: React.MouseEvent) => {
    const cell = resolveCellFromPointer(e.clientX, e.clientY);
    if (!cell) return;
    startEditing(cell.row, cell.col);
  }, [resolveCellFromPointer, startEditing]);

  const handleContextMenu = useCallback((e: React.MouseEvent) => {
    e.preventDefault();
    const cell = resolveCellFromPointer(e.clientX, e.clientY);
    if (!cell) return;
    // If the right-clicked cell is outside the current selection, collapse the
    // selection to that cell; otherwise keep the range and just move active.
    const inside = cell.row >= selRange.startRow && cell.row <= selRange.endRow && cell.col >= selRange.startCol && cell.col <= selRange.endCol;
    setSel(inside ? { ...sel, activeRow: cell.row, activeCol: cell.col } : { activeRow: cell.row, activeCol: cell.col, startRow: cell.row, startCol: cell.col, endRow: cell.row, endCol: cell.col });
    setCtxMenu({ x: e.clientX, y: e.clientY });
  }, [resolveCellFromPointer, sel, selRange]);

  const setFreeze = useCallback((rows: number, cols: number) => {
    onModelChange({ ...model, sheets: model.sheets.map((s, i) => (i === model.activeSheet ? { ...s, freeze: { rows, cols } } : s)) });
  }, [model, onModelChange]);

  // ---- Keyboard ---------------------------------------------------------------
  const handleKeyDown = useCallback((e: React.KeyboardEvent) => {
    const activeRow = sel.activeRow;
    const activeCol = sel.activeCol;

    if (editing) {
      if (e.key === "Enter") {
        e.preventDefault();
        const step = e.shiftKey ? -1 : 1;
        commitEdit();
        setActive(Math.max(0, activeRow + step), activeCol);
        scrollToCell(Math.max(0, activeRow + step), activeCol);
      } else if (e.key === "Tab") {
        e.preventDefault();
        const step = e.shiftKey ? -1 : 1;
        commitEdit();
        setActive(activeRow, Math.max(0, activeCol + step));
        scrollToCell(activeRow, Math.max(0, activeCol + step));
      } else if (e.key === "Escape") {
        e.preventDefault();
        setEditing(null);
      } else if (e.key === "F4") {
        e.preventDefault();
        setEditValue((v) => toggleRef(v));
      }
      return;
    }

    // Clipboard / undo shortcuts.
    if (e.ctrlKey || e.metaKey) {
      const key = e.key.toLowerCase();
      if (key === "c") { e.preventDefault(); doCopy(); return; }
      if (key === "x") { e.preventDefault(); doCut(); return; }
      if (key === "v") { e.preventDefault(); doPaste(); return; }
      if (key === "a") { e.preventDefault(); setSel({ activeRow: 0, activeCol: 0, startRow: 0, startCol: 0, endRow: TOTAL_ROWS - 1, endCol: TOTAL_COLS - 1 }); return; }
      if (key === "z" && e.shiftKey) { e.preventDefault(); return; } // redo handled by store
      if (key === "z") { e.preventDefault(); return; } // undo handled by store
    }

    switch (e.key) {
      case "ArrowDown": e.preventDefault(); { const r = Math.min(TOTAL_ROWS - 1, activeRow + 1); setActive(r, activeCol); scrollToCell(r, activeCol); } break;
      case "ArrowUp": e.preventDefault(); { const r = Math.max(0, activeRow - 1); setActive(r, activeCol); scrollToCell(r, activeCol); } break;
      case "ArrowRight": e.preventDefault(); { const c = Math.min(TOTAL_COLS - 1, activeCol + 1); setActive(activeRow, c); scrollToCell(activeRow, c); } break;
      case "ArrowLeft": e.preventDefault(); { const c = Math.max(0, activeCol - 1); setActive(activeRow, c); scrollToCell(activeRow, c); } break;
      case "Tab": e.preventDefault(); { const c = Math.min(TOTAL_COLS - 1, activeCol + (e.shiftKey ? -1 : 1)); setActive(activeRow, Math.max(0, c)); scrollToCell(activeRow, Math.max(0, c)); } break;
      case "Enter": e.preventDefault(); { const r = Math.min(TOTAL_ROWS - 1, activeRow + (e.shiftKey ? -1 : 1)); setActive(Math.max(0, r), activeCol); scrollToCell(Math.max(0, r), activeCol); } break;
      case "Home": e.preventDefault(); setActive(activeRow, 0); scrollToCell(activeRow, 0); break;
      case "End": e.preventDefault(); { let c = activeCol; for (let cc = TOTAL_COLS - 1; cc >= 0; cc--) { if (rows[activeRow]?.[cc]?.v != null) { c = cc; break; } } setActive(activeRow, c); scrollToCell(activeRow, c); } break;
      case "PageDown": e.preventDefault(); { const r = Math.min(TOTAL_ROWS - 1, activeRow + Math.max(1, Math.floor((viewport.h - HEADER_H) / DEFAULT_ROW_PX))); setActive(r, activeCol); scrollToCell(r, activeCol); } break;
      case "PageUp": e.preventDefault(); { const r = Math.max(0, activeRow - Math.max(1, Math.floor((viewport.h - HEADER_H) / DEFAULT_ROW_PX))); setActive(r, activeCol); scrollToCell(r, activeCol); } break;
      case "F2": e.preventDefault(); startEditing(activeRow, activeCol); break;
      case "Delete":
      case "Backspace": e.preventDefault(); doClear(); break;
      default: {
        // Ctrl+arrow jumps to a data edge.
        if ((e.ctrlKey || e.metaKey) && e.key.startsWith("Arrow")) {
          e.preventDefault();
          const dir = e.key.slice(5);
          let r = activeRow, c = activeCol;
          if (dir === "Up") { while (r > 0 && rows[r - 1]?.[c]?.v != null) r--; }
          else if (dir === "Down") { while (r < TOTAL_ROWS - 1 && rows[r + 1]?.[c]?.v != null) r++; }
          else if (dir === "Left") { while (c > 0 && rows[r]?.[c - 1]?.v != null) c--; }
          else if (dir === "Right") { while (c < TOTAL_COLS - 1 && rows[r]?.[c + 1]?.v != null) c++; }
          setActive(r, c); scrollToCell(r, c);
          return;
        }
        // Shift+arrows extend the selection from the anchor to the new end.
        if (e.shiftKey && e.key.startsWith("Arrow")) {
          e.preventDefault();
          const dir = e.key.slice(5);
          let er = sel.endRow, ec = sel.endCol;
          if (dir === "Down") er = Math.min(TOTAL_ROWS - 1, er + 1);
          else if (dir === "Up") er = Math.max(0, er - 1);
          else if (dir === "Right") ec = Math.min(TOTAL_COLS - 1, ec + 1);
          else if (dir === "Left") ec = Math.max(0, ec - 1);
          setSel((p) => ({ ...p, endRow: er, endCol: ec, activeRow: er, activeCol: ec }));
          scrollToCell(er, ec);
          return;
        }
        if (e.key.length === 1) {
          e.preventDefault();
          startEditing(activeRow, activeCol);
          setEditValue(e.key);
        }
      }
    }
  }, [editing, commitEdit, setActive, scrollToCell, sel, rows, viewport, doCopy, doCut, doPaste, doClear, startEditing]);

  // Ctrl+Home / Ctrl+End handled here (outside the switch since they use ctrl).
  useEffect(() => {
    const el = containerRef.current;
    if (!el) return;
    const onKey = (ev: KeyboardEvent) => {
      if (!(ev.ctrlKey || ev.metaKey)) return;
      const key = ev.key.toLowerCase();
      if (key === "home") {
        ev.preventDefault();
        setSel({ activeRow: 0, activeCol: 0, startRow: 0, startCol: 0, endRow: 0, endCol: 0 });
        scrollToCell(0, 0);
      } else if (key === "end") {
        ev.preventDefault();
        let er = 0, ec = 0;
        for (let r = TOTAL_ROWS - 1; r >= 0; r--) {
          const rr = rows[r];
          if (rr && rr.some((cc) => cc?.v != null)) { er = r; break; }
        }
        for (let cc = TOTAL_COLS - 1; cc >= 0; cc--) {
          let found = false;
          for (let r = 0; r <= er; r++) { if (rows[r]?.[cc]?.v != null) { ec = cc; found = true; break; } }
          if (found) break;
        }
        setSel({ activeRow: er, activeCol: ec, startRow: er, startCol: ec, endRow: er, endCol: ec });
        scrollToCell(er, ec);
      }
    };
    el.addEventListener("keydown", onKey);
    return () => el.removeEventListener("keydown", onKey);
  }, [rows, scrollToCell]);

  // ---- Fill handle ------------------------------------------------------------
  const srcRect = selRange;
  const fillHandlePos = useMemo(() => {
    const x = colOffsets[srcRect.endCol + 1] - 3;
    const y = rowOffsets[srcRect.endRow + 1] - 3;
    return { x, y };
  }, [srcRect, colOffsets, rowOffsets]);

  const startFillDrag = useCallback((e: React.MouseEvent) => {
    e.preventDefault();
    e.stopPropagation();
    const src = selRange;
    const startX = e.clientX;
    const startY = e.clientY;
    setFillDst(src);
    const onMove = (ev: MouseEvent) => {
      const dx = ev.clientX - startX;
      const dy = ev.clientY - startY;
      let dst = { ...src };
      if (Math.abs(dy) >= Math.abs(dx)) {
        const step = Math.round(dy / DEFAULT_ROW_PX);
        dst = { ...src, endRow: dy > 0 ? src.endRow + step : src.startRow + step };
      } else {
        const step = Math.round(dx / DEFAULT_COL_PX);
        dst = { ...src, endCol: dx > 0 ? src.endCol + step : src.startCol + step };
      }
      dst.startRow = Math.max(0, src.startRow);
      dst.startCol = Math.max(0, src.startCol);
      dst.endRow = Math.min(TOTAL_ROWS - 1, Math.max(src.endRow, dst.endRow));
      dst.endCol = Math.min(TOTAL_COLS - 1, Math.max(src.endCol, dst.endCol));
      setFillDst(dst);
    };
    const onUp = () => {
      window.removeEventListener("mousemove", onMove);
      window.removeEventListener("mouseup", onUp);
      setFillDst((dst) => {
        if (dst && (dst.endRow !== src.endRow || dst.endCol !== src.endCol)) {
          onModelChange(applyFill(model, activeIdx, src, dst));
        }
        return null;
      });
    };
    window.addEventListener("mousemove", onMove);
    window.addEventListener("mouseup", onUp);
  }, [selRange, model, activeIdx, onModelChange]);

  // ---- Header click / select + auto-fit ---------------------------------------
  const selectCol = useCallback((c: number, extend: boolean) => {
    if (extend) {
      setSel((p) => ({ ...p, endCol: c, activeCol: c }));
    } else {
      setSel({ activeRow: 0, activeCol: c, startRow: 0, startCol: c, endRow: TOTAL_ROWS - 1, endCol: c });
    }
  }, []);

  const selectRow = useCallback((r: number, extend: boolean) => {
    if (extend) {
      setSel((p) => ({ ...p, endRow: r, activeRow: r }));
    } else {
      setSel({ activeRow: r, activeCol: 0, startRow: r, startCol: 0, endRow: r, endCol: TOTAL_COLS - 1 });
    }
  }, []);

  const selectAll = useCallback(() => {
    setSel({ activeRow: 0, activeCol: 0, startRow: 0, startCol: 0, endRow: TOTAL_ROWS - 1, endCol: TOTAL_COLS - 1 });
  }, []);

  const autoFitCol = useCallback((c: number) => {
    const w = autofitColWidth(rows, c);
    const cw = { ...(sheet?.columnWidths ?? {}), [c]: w };
    onModelChange({ ...model, sheets: model.sheets.map((s, i) => (i === activeIdx ? { ...s, columnWidths: cw } : s)) });
  }, [rows, sheet, model, activeIdx, onModelChange]);

  const autoFitRow = useCallback((r: number) => {
    const h = autofitRowHeight(rows, r, colOffsets[r + 1] - colOffsets[r]);
    const rh = { ...(sheet?.rowHeights ?? {}), [r]: h };
    onModelChange({ ...model, sheets: model.sheets.map((s, i) => (i === activeIdx ? { ...s, rowHeights: rh } : s)) });
  }, [rows, sheet, model, activeIdx, colOffsets, onModelChange]);

  const openFilter = useCallback((c: number, x: number, y: number) => {
    const unique = collectUnique(rows, c);
    setFilterPopup({ col: c, x, y, unique });
  }, [rows]);

  const handleColResize = useCallback((c: number, width: number) => {
    const sheetLocal = model.sheets[activeIdx];
    if (!sheetLocal) return;
    const cw = { ...(sheetLocal.columnWidths ?? {}), [c]: Math.max(20, Math.round(width)) };
    onModelChange({ ...model, sheets: model.sheets.map((s, i) => (i === activeIdx ? { ...s, columnWidths: cw } : s)) });
  }, [model, activeIdx, onModelChange]);

  const handleRowResize = useCallback((r: number, height: number) => {
    const sheetLocal = model.sheets[activeIdx];
    if (!sheetLocal) return;
    const rh = { ...(sheetLocal.rowHeights ?? {}), [r]: Math.max(12, Math.round(height)) };
    onModelChange({ ...model, sheets: model.sheets.map((s, i) => (i === activeIdx ? { ...s, rowHeights: rh } : s)) });
  }, [model, activeIdx, onModelChange]);

  // Status bar stats.
  const stats: SelectionStats | null = useMemo(() => {
    const { startRow, startCol, endRow, endCol } = selRange;
    const rowsC = endRow - startRow + 1;
    const colsC = endCol - startCol + 1;
    let count = 0, nonEmpty = 0, numeric = 0, sum = 0;
    for (let r = startRow; r <= endRow; r++) {
      const row = rows[r];
      if (!row) continue;
      for (let c = startCol; c <= endCol; c++) {
        count++;
        const v = row[c]?.v;
        if (v != null && v !== "") {
          nonEmpty++;
          if (typeof v === "number") { numeric++; sum += v; }
        }
      }
    }
    return { rows: rowsC, cols: colsC, count, nonEmpty, numeric, sum: numeric ? sum : null, avg: numeric ? sum / numeric : null };
  }, [selRange, rows]);

  const activeRef = `${colToLetter(sel.activeCol)}${sel.activeRow + 1}`;

  if (!sheet) {
    return <div style={{ padding: 24, color: "#6e6e73" }}>没有工作表</div>;
  }

  // Frozen panes: the first `fz.rows` data rows / `fz.cols` data cols stay
  // pinned while the rest scrolls. When both are 0 the grid behaves exactly as
  // before (no overlays render). Frozen cells are interactive: their own
  // mousedown selects the frozen coordinate, so a click never edits the wrong
  // scrolled row.
  const fz = getFreeze(sheet);
  const fH = rowOffsets[fz.rows] ?? 0;
  const fW = colOffsets[fz.cols] ?? 0;
  const hasFrozen = fz.rows > 0 || fz.cols > 0;
  const isFrozen = (row: number, col: number) => (fz.rows > 0 && row < fz.rows) || (fz.cols > 0 && col < fz.cols);
  const pickFrozen = (row: number, col: number) => {
    containerRef.current?.focus();
    setSel({ activeRow: row, activeCol: col, startRow: row, startCol: col, endRow: row, endCol: col });
    onActiveCellChange?.(row, col);
  };
  const freezeCell = (row: number, col: number) => {
    const cell = rows[row]?.[col];
    const x = colOffsets[col];
    const y = rowOffsets[row];
    const w = colOffsets[col + 1] - x;
    const h = rowOffsets[row + 1] - y;
    const style: React.CSSProperties = {
      position: "absolute",
      left: x,
      top: y,
      width: w,
      height: h,
      boxSizing: "border-box",
      padding: "1px 4px",
      fontSize: cell?.c?.fontSize ? `${cell.c.fontSize}px` : "13px",
      lineHeight: "20px",
      borderRight: "1px solid var(--border)",
      borderBottom: "1px solid var(--border)",
      ...cellStyleInline(cell),
      ...borderStyleInline(cell),
      overflow: "hidden",
      display: "flex",
      alignItems: "center",
      pointerEvents: "auto",
      cursor: "cell",
    } as React.CSSProperties;
    let align = cell?.c?.align;
    if (!align && cell && typeof cell.v === "number") align = "right";
    if (align) style.textAlign = align === "justify" || align === "fill" ? "justify" : align === "centerContinuous" || align === "distributed" ? "center" : align;
    return (
      <div
        key={`${row}-${col}`}
        style={style}
        onMouseDown={(e) => { e.stopPropagation(); pickFrozen(row, col); }}
        onDoubleClick={(e) => { e.stopPropagation(); startEditing(row, col); }}
        onContextMenu={(e) => { e.preventDefault(); e.stopPropagation(); pickFrozen(row, col); setCtxMenu({ x: e.clientX, y: e.clientY }); }}
      >
        {displayValue(cell)}
      </div>
    );
  };

  const colHeaders = [];
  for (let c = vis.cStart; c <= vis.cEnd; c++) colHeaders.push({ c, x: colOffsets[c], w: colOffsets[c + 1] - colOffsets[c] });
  const rowHeaders = [];
  for (let r = vis.rStart; r <= vis.rEnd; r++) rowHeaders.push({ r, y: rowOffsets[r], h: rowOffsets[r + 1] - rowOffsets[r] });

  const isFullCol = (c: number) => selRange.startCol === c && selRange.endCol === c && selRange.startRow === 0 && selRange.endRow === TOTAL_ROWS - 1;
  const isFullRow = (r: number) => selRange.startRow === r && selRange.endRow === r && selRange.startCol === 0 && selRange.endCol === TOTAL_COLS - 1;

  return (
    <div className="spreadsheet-grid" style={{ display: "flex", flexDirection: "column", height: "100%", background: "var(--surface)" }}>
      <div className="grid-body" style={{ flex: 1, minHeight: 0, position: "relative" }}>
        <div
          ref={containerRef}
          className="spreadsheet-scroll"
          style={{ position: "absolute", inset: 0, overflow: "auto" }}
          onScroll={(e) => { const s = { left: (e.target as HTMLDivElement).scrollLeft, top: (e.target as HTMLDivElement).scrollTop }; setScroll(s); }}
          onMouseDown={handleGridMouseDown}
          onDoubleClick={handleGridDoubleClick}
          onContextMenu={handleContextMenu}
          onKeyDown={handleKeyDown}
          tabIndex={0}
        >
          <div style={{ width: totalWidth + HEADER_W, height: totalHeight + HEADER_H, position: "relative" }}>
            {/* Corner select-all box */}
            <div
              onMouseDown={(e) => { e.preventDefault(); selectAll(); }}
              title="全选"
              style={{ position: "absolute", left: 0, top: 0, width: HEADER_W, height: HEADER_H, background: "var(--surface-2)", borderRight: `1px solid ${GRID_LINE}`, borderBottom: `1px solid ${GRID_LINE}`, cursor: "pointer" }}
            />

            {/* Column headers */}
            <div className="spreadsheet-colheads" style={{ position: "absolute", left: HEADER_W, top: 0, height: HEADER_H, transform: `translateX(${-scroll.left}px)`, width: totalWidth, zIndex: 20, overflow: "visible" }}>
              {colHeaders.map(({ c, x, w }) => {
                const selected = isFullCol(c) || sel.activeCol === c;
                return (
                  <div
                    key={c}
                    className={"col-head" + (selected ? " is-selected" : "")}
                    onMouseDown={(e) => { if ((e.target as HTMLElement).classList.contains("col-resize-handle")) return; e.preventDefault(); selectCol(c, e.shiftKey); }}
                    onDoubleClick={(e) => { if ((e.target as HTMLElement).classList.contains("col-resize-handle")) return; autoFitCol(c); }}
                    style={{ position: "absolute", left: x, top: 0, width: w, height: HEADER_H }}
                  >
                    {colToLetter(c)}
                    <button
                      type="button"
                      title="筛选"
                      onMouseDown={(e) => e.stopPropagation()}
                      onClick={(e) => { e.stopPropagation(); const r = (e.currentTarget.closest(".spreadsheet-colheads") as HTMLElement).getBoundingClientRect(); openFilter(c, r.left + x + 6, r.top + HEADER_H + 2); }}
                      style={{ position: "absolute", right: 8, top: "50%", transform: "translateY(-50%)", width: 14, height: 14, border: "none", background: "transparent", color: filterState?.col === c ? "var(--accent)" : "var(--text-3)", fontSize: 11, padding: 0, cursor: "pointer", lineHeight: 1 }}
                    >
                      ▼
                    </button>
                    <div
                      className="col-resize-handle"
                      style={{ position: "absolute", right: 0, top: 0, width: 5, height: "100%", cursor: "col-resize" }}
                      onMouseDown={(e) => {
                        e.preventDefault(); e.stopPropagation();
                        const startX = e.clientX; const startW = w;
                        const onMove = (ev: MouseEvent) => handleColResize(c, startW + (ev.clientX - startX));
                        const onUp = () => { window.removeEventListener("mousemove", onMove); window.removeEventListener("mouseup", onUp); };
                        window.addEventListener("mousemove", onMove); window.addEventListener("mouseup", onUp);
                      }}
                    />
                  </div>
                );
              })}
            </div>

            {/* Row headers */}
            <div className="spreadsheet-rowheads" style={{ position: "absolute", left: 0, top: HEADER_H, transform: `translateY(${-scroll.top}px)`, height: totalHeight, width: HEADER_W, zIndex: 20, overflow: "visible" }}>
              {rowHeaders.map(({ r, y, h }) => {
                const selected = isFullRow(r) || sel.activeRow === r;
                return (
                  <div
                    key={r}
                    className={"row-head" + (selected ? " is-selected" : "")}
                    onMouseDown={(e) => { if ((e.target as HTMLElement).classList.contains("row-resize-handle")) return; e.preventDefault(); selectRow(r, e.shiftKey); }}
                    onDoubleClick={(e) => { if ((e.target as HTMLElement).classList.contains("row-resize-handle")) return; autoFitRow(r); }}
                    style={{ position: "absolute", left: 0, top: y, width: HEADER_W, height: h }}
                  >
                    {r + 1}
                    <div
                      className="row-resize-handle"
                      style={{ position: "absolute", bottom: 0, left: 0, height: 5, width: "100%", cursor: "row-resize" }}
                      onMouseDown={(e) => {
                        e.preventDefault(); e.stopPropagation();
                        const startY = e.clientY; const startH = h;
                        const onMove = (ev: MouseEvent) => handleRowResize(r, startH + (ev.clientY - startY));
                        const onUp = () => { window.removeEventListener("mousemove", onMove); window.removeEventListener("mouseup", onUp); };
                        window.addEventListener("mousemove", onMove); window.addEventListener("mouseup", onUp);
                      }}
                    />
                  </div>
                );
              })}
            </div>

            {/* Grid content */}
            <div style={{ position: "absolute", left: HEADER_W, top: HEADER_H, width: totalWidth, height: totalHeight }}>
              {colHeaders.map(({ c, x }) => (
                <div key={`gv-${c}`} style={{ position: "absolute", left: x, top: 0, width: 1, height: totalHeight, background: GRID_LINE, pointerEvents: "none" }} />
              ))}
              {rowHeaders.map(({ r, y }) => (
                <div key={`gh-${r}`} style={{ position: "absolute", left: 0, top: y, width: totalWidth, height: 1, background: GRID_LINE, pointerEvents: "none" }} />
              ))}
              {visibleCells.filter(({ row, col }) => !isFrozen(row, col)).map(({ row, col, x, y, w, h, cell }) => {
                const style = {
                  position: "absolute" as const,
                  left: x,
                  top: y,
                  width: w,
                  height: h,
                  boxSizing: "border-box" as const,
                  padding: "1px 4px",
                  fontSize: cell?.c?.fontSize ? `${cell.c.fontSize}px` : "13px",
                  lineHeight: "20px",
                  ...cellStyleInline(cell),
                  ...borderStyleInline(cell),
                  overflow: "hidden",
                  pointerEvents: "none" as const,
                  display: "flex",
                  alignItems: cell?.c?.valign ? (cell.c.valign === "top" ? "flex-start" : cell.c.valign === "bottom" ? "flex-end" : "center") : "center",
                } as React.CSSProperties;
                if (isFilteredOut(row, col)) {
                  style.opacity = 0.35;
                  style.backgroundColor = `color-mix(in srgb, ${style.backgroundColor || "#fff"} 35%, #f1f5f9)`;
                }
                let align = cell?.c?.align;
                if (!align && cell && typeof cell.v === "number") align = "right";
                if (align) style.textAlign = align === "justify" || align === "fill" ? "justify" : align === "centerContinuous" || align === "distributed" ? "center" : align;
                return (
                  <div key={`${row}-${col}`} style={style}>
                    {displayValue(cell)}
                  </div>
                );
              })}

              {selRange && !editing && (
                <div style={{ position: "absolute", left: colOffsets[selRange.startCol], top: rowOffsets[selRange.startRow], width: colOffsets[selRange.endCol + 1] - colOffsets[selRange.startCol], height: rowOffsets[selRange.endRow + 1] - rowOffsets[selRange.startRow], background: "var(--accent-soft)", border: "2px solid var(--accent)", boxSizing: "border-box", pointerEvents: "none", zIndex: 10 }} />
              )}

              {/* Active cell outline */}
              {!editing && (() => {
                const m = findMergeAt(merges, sel.activeRow, sel.activeCol);
                const r = m ?? { startRow: sel.activeRow, startCol: sel.activeCol, endRow: sel.activeRow, endCol: sel.activeCol };
                const ax = colOffsets[r.startCol], ay = rowOffsets[r.startRow];
                const aw = colOffsets[r.endCol + 1] - ax, ah = rowOffsets[r.endRow + 1] - ay;
                return <div style={{ position: "absolute", left: ax, top: ay, width: aw, height: ah, border: "2px solid var(--accent)", boxSizing: "border-box", pointerEvents: "none", zIndex: 11 }} />;
              })()}

              {/* Fill handle dot */}
              {!editing && (() => {
                const fx = colOffsets[selRange.endCol + 1] - 4;
                const fy = rowOffsets[selRange.endRow + 1] - 4;
                return <div onMouseDown={startFillDrag} style={{ position: "absolute", left: fx, top: fy, width: 9, height: 9, background: FILL_COLOR, border: "2px solid #fff", borderRadius: 2, cursor: "crosshair", zIndex: 12, boxShadow: "0 1px 3px rgba(0,0,0,0.35)" }} />;
              })()}

              {/* Fill destination preview */}
              {fillDst && (
                <div style={{ position: "absolute", left: colOffsets[fillDst.startCol], top: rowOffsets[fillDst.startRow], width: colOffsets[fillDst.endCol + 1] - colOffsets[fillDst.startCol], height: rowOffsets[fillDst.endRow + 1] - rowOffsets[fillDst.startRow], border: "2px dashed var(--accent)", boxSizing: "border-box", pointerEvents: "none", zIndex: 12 }} />
              )}

              {/* Editing overlay */}
              {editing && frame && (
                <textarea
                  autoFocus
                  value={editValue}
                  onChange={(e) => setEditValue(e.target.value)}
                  onBlur={commitEdit}
                  onMouseDown={(e) => e.stopPropagation()}
                  style={{
                    position: "absolute",
                    left: frame.x,
                    top: frame.y,
                    width: Math.max(frame.w, 80),
                    height: Math.max(frame.h, 24),
                    boxSizing: "border-box",
                    border: "1px solid var(--accent)",
                    boxShadow: "0 0 0 2px var(--accent-soft)",
                    outline: "none",
                    background: "var(--surface)",
                    font: `${editCellSize(editing, rows)}px -apple-system,Segoe UI,Roboto,sans-serif`,
                    fontWeight: editing ? (rows[editing.row]?.[editing.col]?.c?.bold ? 700 : 400) : 400,
                    color: editing ? resolveColor(rows[editing.row]?.[editing.col]?.c?.color) ?? "#1d1d1f" : "#1d1d1f",
                    textAlign: editing ? (rows[editing.row]?.[editing.col]?.c?.align ? (rows[editing.row]?.[editing.col]?.c?.align === "right" ? "right" : rows[editing.row]?.[editing.col]?.c?.align === "center" ? "center" : "left") : (typeof rows[editing.row]?.[editing.col]?.v === "number" ? "right" : "left")) : "left",
                    padding: "2px 4px",
                    lineHeight: "20px",
                    whiteSpace: rows[editing.row]?.[editing.col]?.c?.wrapText ? "pre-wrap" : "nowrap",
                    overflow: "auto",
                    resize: "none",
                    zIndex: 30,
                  }}
                />
              )}

              {/* Frozen panes overlays (rendered only when freeze is active). */}
              {hasFrozen && (
                <>
                  {fz.rows > 0 && (
                    <div style={{ position: "absolute", left: 0, top: 0, width: totalWidth, height: fH, transform: `translateX(${-scroll.left}px)`, zIndex: 25, background: "var(--surface)", overflow: "hidden" }}>
                      {colHeaders.map(({ c }) => (c >= fz.cols && c <= vis.cEnd ? Array.from({ length: fz.rows }, (_, rr) => freezeCell(rr, c)) : null))}
                    </div>
                  )}
                  {fz.cols > 0 && (
                    <div style={{ position: "absolute", left: 0, top: 0, width: fW, height: totalHeight, transform: `translateY(${-scroll.top}px)`, zIndex: 25, background: "var(--surface)", overflow: "hidden" }}>
                      {rowHeaders.map(({ r }) => (r >= fz.rows && r <= vis.rEnd ? Array.from({ length: fz.cols }, (_, cc) => freezeCell(r, cc)) : null))}
                    </div>
                  )}
                  {fz.rows > 0 && fz.cols > 0 && (
                    <div style={{ position: "absolute", left: 0, top: 0, width: fW, height: fH, zIndex: 26, background: "var(--surface)", overflow: "hidden" }}>
                      {Array.from({ length: fz.rows }, (_, rr) => Array.from({ length: fz.cols }, (_, cc) => freezeCell(rr, cc)))}
                    </div>
                  )}
                </>
              )}
            </div>
          </div>
        </div>

        {/* Filter popup */}
        {filterPopup && (
          <AutoFilterDropdown
            x={filterPopup.x}
            y={filterPopup.y}
            unique={filterPopup.unique}
            initial={filterState?.col === filterPopup.col ? filterState.criteria : { allowed: new Set<string>(), search: "" }}
            onApply={(criteria) => applyFilter(filterPopup.col, criteria)}
            onClear={clearFilter}
            onClose={() => setFilterPopup(null)}
          />
        )}

        {/* Right-click context menu */}
        {ctxMenu && (
          <ContextMenu
            x={ctxMenu.x}
            y={ctxMenu.y}
            onClose={() => setCtxMenu(null)}
            items={[
              { label: "撤销", onClick: () => undo(), disabled: !canUndo },
              { label: "重做", onClick: () => redo(), disabled: !canRedo },
              { separator: true },
              { label: "剪切", onClick: () => doCut() },
              { label: "复制", onClick: () => doCopy() },
              { label: "粘贴", onClick: () => doPaste() },
              { label: "清空内容", onClick: () => doClear() },
              { separator: true },
              { label: "在上方插入行", onClick: () => onModelChange(insertRows(model, activeIdx, selRange.startRow, 1)) },
              { label: "在下方插入行", onClick: () => onModelChange(insertRows(model, activeIdx, selRange.endRow + 1, 1)) },
              { label: "在左侧插入列", onClick: () => onModelChange(insertCols(model, activeIdx, selRange.startCol, 1)) },
              { label: "在右侧插入列", onClick: () => onModelChange(insertCols(model, activeIdx, selRange.endCol + 1, 1)) },
              { separator: true },
              { label: "删除行", onClick: () => onModelChange(deleteRows(model, activeIdx, selRange.startRow, selRange.endRow - selRange.startRow + 1)) },
              { label: "删除列", onClick: () => onModelChange(deleteCols(model, activeIdx, selRange.startCol, selRange.endCol - selRange.startCol + 1)) },
              { separator: true },
              { label: "升序排序", onClick: () => onModelChange(quickSort(model, activeIdx, { startRow: selRange.startRow, endRow: selRange.endRow }, selRange.startCol, "asc", true)) },
              { label: "降序排序", onClick: () => onModelChange(quickSort(model, activeIdx, { startRow: selRange.startRow, endRow: selRange.endRow }, selRange.startCol, "desc", true)) },
              { separator: true },
              { label: fz.rows > 0 ? "取消冻结首行" : "冻结首行", onClick: () => setFreeze(fz.rows > 0 ? 0 : 1, fz.cols) },
              { label: fz.cols > 0 ? "取消冻结首列" : "冻结首列", onClick: () => setFreeze(fz.rows, fz.cols > 0 ? 0 : 1) },
            ]}
          />
        )}
      </div>

      {/* Status bar */}
      <SelectionStatusBar activeRef={activeRef} stats={stats} state={editing ? "编辑中" : "就绪"} sheetName={sheet?.name} />
    </div>
  );
}

function editCellSize(editing: { row: number; col: number }, rows: Cell[][]): number {
  const fs = rows[editing.row]?.[editing.col]?.c?.fontSize;
  return fs ?? 13;
}

// Cycle absolute/relative refs: $A$1 -> A$1 -> $A1 -> A1 -> $A$1
function toggleRef(value: string): string {
  const next = { "$A$1": "A$1", "A$1": "$A1", "$A1": "A1", "A1": "$A$1" } as Record<string, string>;
  return next[value] ?? value;
}
