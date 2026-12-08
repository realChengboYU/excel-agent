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
import type { WorkbookCollection } from "./lib/workbooks";
import { newCollection, switchWorkbook as switchWorkbookIn, addWorkbook as addWorkbookIn } from "./lib/workbooks";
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
  workbooks: WorkbookModel[];
  activeWorkbook: number;
  switchWorkbook: (index: number) => void;
  addWorkbook: (wb: WorkbookModel) => void;
  newWorkbook: () => void;
  handleRef: React.RefObject<ExcelWorkbookHandle | null>;
  selection: GridSelection;
  setSelection: (sel: GridSelection) => void;
}

const WorkbookContext = createContext<WorkbookContextValue | null>(null);

export function WorkbookProvider({ children }: { children: ReactNode }) {
  const [collection, setCollectionState] = useState<WorkbookCollection>(() => newCollection(initialModel));
  const [history, setHistory] = useState<WorkbookCollection[]>([]);
  const [future, setFuture] = useState<WorkbookCollection[]>([]);
  const [dirty, setDirty] = useState(false);
  const [selection, setSelection] = useState<GridSelection>(DEFAULT_SELECTION);
  const handleRef = useRef<ExcelWorkbookHandle | null>(null);

  const collectionRef = useRef(collection);
  collectionRef.current = collection;

  const model = collection.workbooks[collection.active];

  const setModel = useCallback((next: WorkbookModel) => {
    const prev = collectionRef.current;
    setHistory((h) => [...h.slice(-(HISTORY_LIMIT - 1)), prev]);
    setFuture([]);
    setDirty(true);
    const nextColl = { ...prev, workbooks: prev.workbooks.map((w, i) => (i === prev.active ? next : w)) };
    collectionRef.current = nextColl;
    setCollectionState(nextColl);
  }, []);

  const markSaved = useCallback(() => setDirty(false), []);

  const save = useCallback(async () => {
    await saveWorkbookFile(collectionRef.current.workbooks[collectionRef.current.active]);
    setDirty(false);
  }, []);

  const undo = useCallback(() => {
    setHistory((h) => {
      if (h.length === 0) return h;
      const prev = h[h.length - 1];
      setFuture((f) => [...f, collectionRef.current]);
      collectionRef.current = prev;
      setCollectionState(prev);
      return h.slice(0, -1);
    });
  }, []);

  const redo = useCallback(() => {
    setFuture((f) => {
      if (f.length === 0) return f;
      const next = f[f.length - 1];
      setHistory((h) => [...h, collectionRef.current]);
      collectionRef.current = next;
      setCollectionState(next);
      return f.slice(0, -1);
    });
  }, []);

  const switchWorkbook = useCallback((index: number) => {
    const nc = switchWorkbookIn(collectionRef.current, index);
    if (nc === collectionRef.current) return;
    collectionRef.current = nc;
    setCollectionState(nc);
    setSelection(DEFAULT_SELECTION);
  }, []);

  const addWorkbook = useCallback((wb: WorkbookModel) => {
    const nc = addWorkbookIn(collectionRef.current, wb);
    collectionRef.current = nc;
    setCollectionState(nc);
  }, []);

  const newWorkbook = useCallback(() => {
    const prev = collectionRef.current;
    const wb: WorkbookModel = { activeSheet: 0, sheets: [{ name: "Sheet1", rows: [[]] }] };
    const nc = { ...prev, workbooks: [...prev.workbooks, wb], active: prev.workbooks.length };
    setHistory((h) => [...h.slice(-(HISTORY_LIMIT - 1)), prev]);
    setFuture([]);
    setDirty(true);
    collectionRef.current = nc;
    setCollectionState(nc);
    setSelection(DEFAULT_SELECTION);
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
      workbooks: collection.workbooks,
      activeWorkbook: collection.active,
      switchWorkbook,
      addWorkbook,
      newWorkbook,
      handleRef,
      selection,
      setSelection,
    }),
    [model, setModel, undo, redo, history.length, future.length, dirty, markSaved, save, collection, switchWorkbook, addWorkbook, newWorkbook, selection]
  );

  return <WorkbookContext.Provider value={value}>{children}</WorkbookContext.Provider>;
}

export function useWorkbook(): WorkbookContextValue {
  const ctx = useContext(WorkbookContext);
  if (!ctx) throw new Error("useWorkbook must be used within a WorkbookProvider");
  return ctx;
}
