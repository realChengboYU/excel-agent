export type Row = Record<string, unknown> & { id: string };

export type Column = {
  key: string;
  title: string;
  type?: "text" | "number" | "date";
};

export type AgentAction =
  | { type: "edit_cell"; rowId: string; column: string; value: unknown }
  | { type: "add_row"; row: Record<string, unknown> }
  | { type: "delete_row"; rowId: string }
  | { type: "sort"; column: string; direction?: "asc" | "desc" }
  | { type: "filter"; column: string; value: unknown };

export const SAMPLE_COLUMNS: Column[] = [
  { key: "name", title: "姓名", type: "text" },
  { key: "age", title: "年龄", type: "number" },
  { key: "team", title: "团队", type: "text" },
  { key: "score", title: "评分", type: "number" },
];

export const SAMPLE_ROWS: Row[] = [
  { id: "1", name: "Ada", age: 36, team: "core", score: 95 },
  { id: "2", name: "Linus", age: 55, team: "kernel", score: 88 },
  { id: "3", name: "Grace", age: 40, team: "core", score: 91 },
  { id: "4", name: "Margaret", age: 33, team: "navy", score: 84 },
];
