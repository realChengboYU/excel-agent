import { describe, expect, it } from "vitest";

import { applyActionsToState, deriveVisible, type TableState } from "./actions";
import type { AgentAction, Row } from "./table";

function makeState(rows: Row[], filters: TableState["filters"] = [], sort: TableState["sort"] = null) {
  return { allRows: [...rows], filters: [...filters], sort };
}

describe("applyActionsToState", () => {
  it("edit_cell changes the matching cell", () => {
    const state = makeState([{ id: "1", name: "Ada" }]);
    const action: AgentAction = { type: "edit_cell", rowId: "1", column: "name", value: "Grace" };
    const result = applyActionsToState(state, [action]);
    expect(result.applied).toBe(1);
    expect(result.skipped).toBe(0);
    expect(state.allRows[0].name).toBe("Grace");
  });

  it("add_row grows the row list", () => {
    const state = makeState([{ id: "1", name: "Ada" }]);
    const action: AgentAction = { type: "add_row", row: { name: "Linus" } };
    const result = applyActionsToState(state, [action]);
    expect(result.applied).toBe(1);
    expect(state.allRows).toHaveLength(2);
    expect(state.allRows[1].name).toBe("Linus");
  });

  it("delete_row removes by id", () => {
    const state = makeState([
      { id: "1", name: "Ada" },
      { id: "2", name: "Linus" },
    ]);
    const action: AgentAction = { type: "delete_row", rowId: "1" };
    const result = applyActionsToState(state, [action]);
    expect(result.applied).toBe(1);
    expect(state.allRows.map((r) => r.id)).toEqual(["2"]);
  });

  it("unknown rowId/column is skipped and counted", () => {
    const state = makeState([{ id: "1", name: "Ada" }]);
    const actions: AgentAction[] = [
      { type: "edit_cell", rowId: "nope", column: "name", value: "x" },
      { type: "edit_cell", rowId: "1", column: "nope", value: "y" },
    ];
    const result = applyActionsToState(state, actions);
    expect(result.applied).toBe(0);
    expect(result.skipped).toBe(2);
    expect(state.allRows[0].name).toBe("Ada");
  });

  it("sort records the sort", () => {
    const state = makeState([{ id: "1", name: "Ada" }]);
    const action: AgentAction = { type: "sort", column: "name", direction: "desc" };
    const result = applyActionsToState(state, [action]);
    expect(result.applied).toBe(1);
    expect(state.sort).toEqual({ column: "name", direction: "desc" });
  });

  it("filter records/updates the filter", () => {
    const state = makeState([{ id: "1", team: "a" }]);
    const result = applyActionsToState(state, [{ type: "filter", column: "team", value: "a" }]);
    expect(result.applied).toBe(1);
    expect(state.filters).toEqual([{ column: "team", value: "a" }]);
  });
});

describe("deriveVisible", () => {
  it("returns all rows in order with no filter/sort", () => {
    const state = makeState([
      { id: "1", name: "B" },
      { id: "2", name: "A" },
    ]);
    expect(deriveVisible(state).map((r) => r.name)).toEqual(["B", "A"]);
  });

  it("filter subsets the rows", () => {
    const state = makeState(
      [
        { id: "1", team: "a" },
        { id: "2", team: "b" },
      ],
      [{ column: "team", value: "a" }]
    );
    expect(deriveVisible(state).map((r) => r.id)).toEqual(["1"]);
  });

  it("sort orders numeric columns ascending", () => {
    const state = makeState(
      [
        { id: "1", score: 10 },
        { id: "2", score: 5 },
      ],
      [],
      { column: "score", direction: "asc" }
    );
    expect(deriveVisible(state).map((r) => r.score)).toEqual([5, 10]);
  });
});
