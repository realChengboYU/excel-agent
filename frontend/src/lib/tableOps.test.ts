import { describe, it, expect } from "vitest";
import { autofitColWidth, autofitRowHeight } from "./autoFit";
import { sortRange, quickSort } from "./sort";
import { collectUnique, valueMatches } from "./filter";
import type { WorkbookModel } from "./workbookModel";
import { Cell } from "./workbookModel";

describe("autoFit", () => {
  it("widens a column for long CJK content and clamps", () => {
    const rows: Cell[][] = [[{ v: "产品研发中心8月份绩效评价" }]];
    const w = autofitColWidth(rows, 0);
    expect(w).toBeGreaterThan(60);
    expect(w).toBeLessThanOrEqual(420);
  });
  it("returns a default width for empty columns", () => {
    expect(autofitColWidth([[]], 0)).toBe(100);
  });
  it("row height grows with newlines", () => {
    const rows: Cell[][] = [[{ v: "a" }], [{ v: "line1\nline2\nline3" }]];
    const h1 = autofitRowHeight(rows, 1, 200);
    expect(h1).toBeGreaterThanOrEqual(40);
  });
});

describe("sortRange / quickSort", () => {
  function m(): WorkbookModel {
    return {
      activeSheet: 0,
      sheets: [{ name: "S", rows: [[{ v: "name" }], [{ v: "b" }], [{ v: "a" }], [{ v: "c" }]] }],
    };
  }
  it("sorts rows ascending by a column, skipping header", () => {
    const next = quickSort(m(), 0, { startRow: 0, endRow: 3 }, 0, "asc", true);
    expect(next.sheets[0].rows[0][0].v).toBe("name");
    expect(next.sheets[0].rows[1][0].v).toBe("a");
    expect(next.sheets[0].rows[2][0].v).toBe("b");
    expect(next.sheets[0].rows[3][0].v).toBe("c");
  });
  it("multi-level sort applies levels in order", () => {
    const mm = {
      activeSheet: 0,
      sheets: [{ name: "S", rows: [[{ v: "x" }, { v: 2 }], [{ v: "x" }, { v: 1 }], [{ v: "a" }, { v: 5 }]] }],
    } as WorkbookModel;
    const next = sortRange(mm, 0, { startRow: 0, endRow: 2 }, [{ col: 0, dir: "asc" }, { col: 1, dir: "asc" }], false);
    expect(next.sheets[0].rows[0][0].v).toBe("a");
    expect(next.sheets[0].rows[1][0].v).toBe("x");
    expect(next.sheets[0].rows[1][1].v).toBe(1);
    expect(next.sheets[0].rows[2][1].v).toBe(2);
  });
});

describe("filter helpers", () => {
  it("collectUnique counts distinct values", () => {
    const rows: Cell[][] = [[{ v: "A" }], [{ v: "B" }], [{ v: "A" }]];
    const u = collectUnique(rows, 0);
    expect(u.find((e) => e.value === "A")?.count).toBe(2);
    expect(u.find((e) => e.value === "B")?.count).toBe(1);
  });
  it("valueMatches honors allowed set + search", () => {
    expect(valueMatches("A", { allowed: new Set(["A", "B"]), search: "" })).toBe(true);
    expect(valueMatches("C", { allowed: new Set(["A", "B"]), search: "" })).toBe(false);
    expect(valueMatches("apple", { allowed: new Set<string>(), search: "app" })).toBe(true);
  });
});
