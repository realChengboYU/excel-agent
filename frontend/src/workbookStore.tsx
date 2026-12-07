/**
 * Workbook-level React context.
 *
 * Holds the current `WorkbookModel` and an imperative handle to the
 * `<ExcelWorkbook>` grid so chat / toolbar code can push a model or observe
 * edits. The grid itself is the source of truth for user edits; it reports
 * changes back through `setModel`. External pushes (e.g. an agent applying an
 * action) go through `handleRef.current.applyModel(model)`.
 */

import { createContext, useContext, useMemo, useRef, useState, type ReactNode } from "react";
import type { WorkbookModel } from "./lib/workbookModel";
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

interface WorkbookContextValue {
  model: WorkbookModel;
  setModel: (model: WorkbookModel) => void;
  handleRef: React.RefObject<ExcelWorkbookHandle | null>;
}

const WorkbookContext = createContext<WorkbookContextValue | null>(null);

export function WorkbookProvider({ children }: { children: ReactNode }) {
  const [model, setModel] = useState<WorkbookModel>(initialModel);
  const handleRef = useRef<ExcelWorkbookHandle | null>(null);

  const value = useMemo(() => ({ model, setModel, handleRef }), [model]);

  return <WorkbookContext.Provider value={value}>{children}</WorkbookContext.Provider>;
}

export function useWorkbook(): WorkbookContextValue {
  const ctx = useContext(WorkbookContext);
  if (!ctx) throw new Error("useWorkbook must be used within a WorkbookProvider");
  return ctx;
}
