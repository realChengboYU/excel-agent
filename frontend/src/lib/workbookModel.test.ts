import { applyAgentActions, applyAgentActions as apply } from "./workbookModel";
import type { WorkbookModel } from "./workbookModel";

const model = (): WorkbookModel => ({
  activeSheet: 0,
  sheets: [{ name: "Sheet1", rows: [
    [{ v: "Name" }, { v: "Age" }],
    [{ v: "Ada" }, { v: 36 }],
    [{ v: "Linus" }, { v: 55 }],
  ]}],
});

describe("applyAgentActions", () => {
  it("edit_cell sets a cell by sheet name + A1", () => {
    const m = model();
    const r = apply(m, [{ type: "edit_cell", sheet: "Sheet1", cell: "B2", value: 41 }]);
    expect(r).toEqual({ applied: 1, skipped: 0 });
    expect(m.sheets[0].rows[1][1].v).toBe(41);
  });
  it("edit to an unknown sheet/cell is skipped", () => {
    const m = model();
    const r = apply(m, [
      { type: "edit_cell", sheet: "Nope", cell: "A1", value: 1 },
      { type: "edit_cell", sheet: "Sheet1", cell: "Z99", value: 1 },
    ]);
    expect(r.skipped).toBe(2);
  });
  it("empty string and zero are applied, not skipped", () => {
    const m = model();
    expect(apply(m, [{ type: "edit_cell", sheet: 0, cell: "B2", value: "" }]).applied).toBe(1);
    expect(m.sheets[0].rows[1][1].v).toBe("");
    expect(apply(m, [{ type: "edit_cell", sheet: 0, cell: "B2", value: 0 }]).applied).toBe(1);
    expect(m.sheets[0].rows[1][1].v).toBe(0);
  });
  it("add_row inserts a row after Excel row `at` (1-based)", () => {
    const m = model();
    const r = apply(m, [{ type: "add_row", sheet: 0, at: 2, values: ["Grace", 40] }]);
    expect(r.applied).toBe(1);
    // Excel row 2 is array index 1 (Ada); the new row lands at array index 2.
    expect(m.sheets[0].rows[2].map((c) => c.v)).toEqual(["Grace", 40]);
    expect(m.sheets[0].rows).toHaveLength(4);
  });
  it("delete_row removes the Excel row `row` (1-based)", () => {
    const m = model();
    // Excel row 2 = array index 1 (Ada) -> delete it, header stays at index 0.
    apply(m, [{ type: "delete_row", sheet: 0, row: 2 }]);
    expect(m.sheets[0].rows).toHaveLength(2);
    expect(m.sheets[0].rows[0][0].v).toBe("Name");
  });
  it("sort_range sorts rows in a range by a column (A1)", () => {
    const m = model();
    apply(m, [{ type: "sort_range", sheet: 0, range: "A2:B3", column: "B", direction: "desc" }]);
    expect(m.sheets[0].rows[1][1].v).toBe(55); // Linus first (age desc)
  });
  it("filter records a non-destructive column filter on the sheet", () => {
    const m = model();
    apply(m, [{ type: "filter", sheet: 0, range: "A1:B3", column: "B", value: 36 }]);
    expect(m.sheets[0].filter).toEqual({ column: "B", value: 36 });
    expect(m.sheets[0].rows).toHaveLength(3); // rows unchanged
  });
  it("applies a batch and reports applied/skipped, never throws", () => {
    const m = model();
    expect(() =>
      apply(m, [
        { type: "edit_cell", sheet: 0, cell: "A1", value: "X" },
        { type: "delete_row", sheet: 0, row: 99 },
      ])
    ).not.toThrow();
  });
});
