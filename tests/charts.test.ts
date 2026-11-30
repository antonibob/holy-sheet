/**
 * Charts (roadmap #8 / issue #5).
 *
 * propose_chart is staged like propose_write: the executor never touches the
 * sheet, it hands a PendingChart to the UI and the user accepts or rejects.
 */

import { describe, expect, it } from "vitest";
import { TOOL_NAMES, TOOLS } from "../src/model/tools.js";
import { createExecutor, type Host, type PendingChart } from "../src/office/executor.js";

function call(name: string, args: Record<string, unknown> = {}) {
  return { id: `t${Math.random().toString(36).slice(2)}`, name, args };
}

function fakeHost(values: unknown[][]): Host {
  return {
    getSheetContext: async () => ({
      sheetName: "Sheet1",
      usedRangeAddress: values.length ? "A1" : null,
      rowCount: values.length,
      columnCount: values[0]?.length ?? 0,
      selectionAddress: null,
      sample: values as never,
      tables: [],
    }),
    getSheetNames: async () => ["Sheet1"],
    readRange: async (address: string) => ({
      address,
      values: values as never,
      truncated: false,
      totalRows: values.length,
    }),
    readFormulas: async (address: string) => ({
      address,
      formulas: values as never,
      truncated: false,
      totalRows: values.length,
    }),
    createTable: async (address: string) => ({ address }),
  };
}

describe("propose_chart tool", () => {
  it("is registered in the tool list", () => {
    expect(TOOL_NAMES).toContain("propose_chart");
    const schema = TOOLS.find((t) => t.function.name === "propose_chart");
    expect(schema?.function.parameters.required).toEqual(["address", "chartType"]);
  });

  it("requires an address", async () => {
    const staged: PendingChart[] = [];
    const exec = createExecutor({
      host: fakeHost([["a", 1]]),
      stageWrite: () => {},
      stageChart: (c) => staged.push(c),
    });
    const res = await exec(call("propose_chart", { chartType: "column" }));
    expect(res.isError).toBe(true);
    expect(staged).toHaveLength(0);
  });

  it("rejects an unknown chart type instead of guessing", async () => {
    const exec = createExecutor({
      host: fakeHost([["a", 1]]),
      stageWrite: () => {},
      stageChart: () => {},
    });
    const res = await exec(call("propose_chart", { address: "A1:B2", chartType: "radar" }));
    expect(res.isError).toBe(true);
  });

  it("stages a chart proposal without touching the sheet", async () => {
    const staged: PendingChart[] = [];
    const exec = createExecutor({
      host: fakeHost([["Month", "Total"], ["Jan", 100]]),
      stageWrite: () => {},
      stageChart: (c) => staged.push(c),
    });
    const res = await exec(call("propose_chart", { address: "Sheet1!A1:B2", chartType: "line", title: "Totals" }));
    expect(res.isError).toBeUndefined();
    const c = res.content as { staged: boolean; address: string; chartType: string; title?: string };
    expect(c.staged).toBe(true);
    expect(c.address).toBe("Sheet1!A1:B2");
    expect(c.chartType).toBe("line");
    expect(c.title).toBe("Totals");
    expect(staged).toHaveLength(1);
    expect(staged[0]).toMatchObject({ address: "Sheet1!A1:B2", chartType: "line", title: "Totals" });
  });

  it("accepts every valid chart type and omits an absent title", async () => {
    for (const chartType of ["column", "bar", "line", "pie"] as const) {
      const staged: PendingChart[] = [];
      const exec = createExecutor({
        host: fakeHost([["a", 1]]),
        stageWrite: () => {},
        stageChart: (c) => staged.push(c),
      });
      const res = await exec(call("propose_chart", { address: "A1:B2", chartType }));
      expect(res.isError).toBeUndefined();
      expect(staged[0]?.chartType).toBe(chartType);
      expect(staged[0]?.title).toBeUndefined();
    }
  });
});
