import { createElement } from "react";
import { buildChartData } from "./chart";
import { render, screen } from "@testing-library/react";
import { ChartPanel } from "@/components/ChartPanel";

describe("buildChartData", () => {
  it("returns labels from column A and series from numeric column B for a header+data grid", () => {
    const rows: unknown[][] = [
      ["n", "v"],
      ["a", 1],
      ["b", 2],
    ];
    const data = buildChartData(rows, { chart_type: "bar", x_col: "A", y_col: "B" });
    expect(data).toEqual({ labels: ["a", "b"], series: [1, 2] });
  });

  it("skips rows whose y value is not a finite number", () => {
    const rows: unknown[][] = [
      ["n", "v"],
      ["a", 1],
      ["b", "x"],
      ["c", 3],
    ];
    const data = buildChartData(rows, { chart_type: "line", x_col: "A", y_col: "B" });
    expect(data).toEqual({ labels: ["a", "c"], series: [1, 3] });
  });

  it("returns empty labels/series when a column is out of range of the data", () => {
    const rows: unknown[][] = [
      ["n", "v"],
      ["a", 1],
      ["b", 2],
    ];
    const data = buildChartData(rows, { chart_type: "bar", x_col: "Z", y_col: "B" });
    expect(data).toEqual({ labels: [], series: [] });
  });
});

describe("ChartPanel", () => {
  it("renders a 'no numeric data' placeholder when the series is empty", () => {
    render(
      createElement(ChartPanel, {
        rows: [
          ["n", "v"],
          ["a", "not a number"],
        ],
        spec: { chart_type: "bar", x_col: "A", y_col: "B" },
      })
    );
    expect(screen.getByText("no numeric data")).toBeTruthy();
  });
});
