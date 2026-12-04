import {
  createContext,
  useContext,
  useMemo,
  useRef,
  useState,
  type ReactNode,
} from "react";

import {
  applyActionsToState,
  deriveVisible,
  type Sort,
  type Filter,
} from "./lib/actions";
import type { AgentAction, Column, Row } from "./lib/table";
import { SAMPLE_COLUMNS, SAMPLE_ROWS } from "./lib/table";

interface TableState {
  columns: Column[];
  allRows: Row[];
  filters: Filter[];
  sort: Sort;
}

const initialState: TableState = {
  columns: SAMPLE_COLUMNS,
  allRows: SAMPLE_ROWS,
  filters: [],
  sort: null,
};

interface TableContextValue {
  state: TableState;
  visRows: Row[];
  columnKeys: string[];
  replaceData: (columns: Column[], rows: Row[]) => void;
  applyActions: (actions: AgentAction[]) => { applied: number; skipped: number };
  editCellByHost: (rowId: string, column: string, value: unknown) => void;
}

const TableContext = createContext<TableContextValue | null>(null);

export function TableProvider({ children }: { children: ReactNode }) {
  const [state, setState] = useState<TableState>(initialState);
  const stateRef = useRef(state);
  stateRef.current = state;

  const replaceData = useMemo(
    () => (columns: Column[], rows: Row[]) => {
      setState({ columns, allRows: rows, filters: [], sort: null });
    },
    []
  );

  const applyActions = useMemo(
    () => (actions: AgentAction[]) => {
      const cur = stateRef.current;
      const next = {
        allRows: cur.allRows.map((r) => ({ ...r })),
        filters: [...cur.filters],
        sort: cur.sort,
      };
      const res = applyActionsToState(next, actions);
      setState({
        ...cur,
        allRows: next.allRows,
        filters: next.filters,
        sort: next.sort,
      });
      return res;
    },
    []
  );

  const editCellByHost = useMemo(
    () => (rowId: string, column: string, value: unknown) => {
      const cur = stateRef.current;
      const next = cur.allRows.map((r) =>
        r.id === rowId ? { ...r, [column]: value } : r
      );
      setState({ ...cur, allRows: next });
    },
    []
  );

  const visRows = useMemo(
    () => deriveVisible({ allRows: state.allRows, filters: state.filters, sort: state.sort }),
    [state]
  );

  const columnKeys = useMemo(() => state.columns.map((c) => c.key), [state.columns]);

  const value = useMemo(
    () => ({ state, visRows, columnKeys, replaceData, applyActions, editCellByHost }),
    [state, visRows, columnKeys, replaceData, applyActions, editCellByHost]
  );

  return <TableContext.Provider value={value}>{children}</TableContext.Provider>;
}

export function useTable(): TableContextValue {
  const ctx = useContext(TableContext);
  if (!ctx) throw new Error("useTable must be used within a TableProvider");
  return ctx;
}
