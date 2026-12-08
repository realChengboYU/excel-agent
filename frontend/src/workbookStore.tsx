/**
 * Workbook-level React context.
 *
 * Holds the current `WorkbookModel` plus an undo/redo history, and an
 * imperative handle to the grid so chat / toolbar code can push a model. The
 * grid is the source of truth for user edits; it reports changes back through
 * `setModel`. External pushes (e.g. an agent applying an action, or an import)
 * go through `handleRef.current.applyModel(model)`.
 */

import { createContext, useContext, useMemo, useRef, useState, useCallback, type ReactNode } from "react";
import type { WorkbookModel } from "./lib/workbookModel";
import { saveWorkbook as saveWorkbookFile } from "./lib/fileIo";
import type { ExcelWorkbookHandle } from "./components/ExcelWorkbook";

const initialModel: WorkbookModel = {
  activeSheet: 0,
  sheets: [
    {
      name: "Sheet1",
      rows: [
        [{ v: "Name" }, { v: "Age" }],
        [{ v: "Ada" }, { v: 36 }],
        [{ v: "Linus" }, { v: 55 }],
      ],
    },
  ],
};

const HISTORY_LIMIT = 50;

export interface GridSelection {
  activeRow: number;
  activeCol: number;
  startRow: number;
  startCol: number;
  endRow: number;
  endCol: number;
}

const DEFAULT_SELECTION: GridSelection = { activeRow: 0, activeCol: 0, startRow: 0, startCol: 0, endRow: 0, endCol: 0 };

interface WorkbookContextValue {
  model: WorkbookModel;
  setModel: (model: WorkbookModel) => void;
  undo: () => void;
  redo: () => void;
  canUndo: boolean;
  canRedo: boolean;
  dirty: boolean;
  markSaved: () => void;
  save: () => Promise<void>;
  handleRef: React.RefObject<ExcelWorkbookHandle | null>;
  selection: GridSelection;
  setSelection: (sel: GridSelection) => void;
}

const WorkbookContext = createContext<WorkbookContextValue | null>(null);

export function WorkbookProvider({ children }: { children: ReactNode }) {
  const [model, setModelState] = useState<WorkbookModel>(initialModel);
  const [history, setHistory] = useState<WorkbookModel[]>([]);
  const [future, setFuture] = useState<WorkbookModel[]>([]);
  const [dirty, setDirty] = useState(false);
  const [selection, setSelection] = useState<GridSelection>(DEFAULT_SELECTION);
  const handleRef = useRef<ExcelWorkbookHandle | null>(null);

  const modelRef = useRef(model);
  modelRef.current = model;

  const setModel = useCallback((next: WorkbookModel) => {
    setHistory((h) => [...h.slice(-(HISTORY_LIMIT - 1)), modelRef.current]);
    setFuture([]);
    setDirty(true);
    modelRef.current = next;
    setModelState(next);
  }, []);

  const markSaved = useCallback(() => setDirty(false), []);

  const save = useCallback(async () => {
    await saveWorkbookFile(modelRef.current);
    setDirty(false);
  }, []);

  const undo = useCallback(() => {
    setHistory((h) => {
      if (h.length === 0) return h;
      const prev = h[h.length - 1];
      setFuture((f) => [...f, modelRef.current]);
      modelRef.current = prev;
      setModelState(prev);
      return h.slice(0, -1);
    });
  }, []);

  const redo = useCallback(() => {
    setFuture((f) => {
      if (f.length === 0) return f;
      const next = f[f.length - 1];
      setHistory((h) => [...h, modelRef.current]);
      modelRef.current = next;
      setModelState(next);
      return f.slice(0, -1);
    });
  }, []);

  const value = useMemo(
    () => ({
      model,
      setModel,
      undo,
      redo,
      canUndo: history.length > 0,
      canRedo: future.length > 0,
      dirty,
      markSaved,
      save,
      handleRef,
      selection,
      setSelection,
    }),
    [model, setModel, undo, redo, history.length, future.length, dirty, markSaved, save, selection]
  );

  return <WorkbookContext.Provider value={value}>{children}</WorkbookContext.Provider>;
}

export function useWorkbook(): WorkbookContextValue {
  const ctx = useContext(WorkbookContext);
  if (!ctx) throw new Error("useWorkbook must be used within a WorkbookProvider");
  return ctx;
}
