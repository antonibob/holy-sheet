import { describe, it, expect } from "vitest";
import { runBenchmarks, runTask } from "../bench/run.js";
import { TASKS } from "../bench/scenarios.js";
import { evaluateFormula, computedGrid } from "../bench/eval.js";
import { makeGridHost } from "../bench/host.js";
import { cellAt, expectCell, expectFormula, expectGrid } from "../bench/score.js";
import type { ScoringContext } from "../bench/types.js";

describe("formula evaluator", () => {
  const grid = [
    ["Item", 2],
    ["Item", 3],
    ["Total", "=SUM(A1:B2)"],
    ["Avg", "=AVERAGE(B1:B2)"],
    ["Calc", "=B1*10"],
    ["Ref", "=B2/2"],
    ["Bad", "=FOO(1)"],
  ];

  it("resolves range functions after a recalculation", () => {
    const computed = computedGrid(grid as never);
    expect(cellAt(computed, "B3")).toBe(5);
    expect(cellAt(computed, "B4")).toBe(2.5);
  });

  it("resolves arithmetic over cell references", () => {
    const computed = computedGrid(grid as never);
    expect(cellAt(computed, "B5")).toBe(20);
    expect(cellAt(computed, "B6")).toBe(1.5);
  });

  it("leaves unsupported formulas unresolved (scorers fail them)", () => {
    expect(evaluateFormula(grid as never, "=FOO(1)")).toBeNull();
    expect(cellAt(computedGrid(grid as never), "B7")).toBe("=FOO(1)");
  });
});

describe("scoring helpers", () => {
  const ctx: ScoringContext = {
    grid: [
      ["Name", "Amount"],
      ["a", 1],
      ["b", "=SUM(B2:B2)*4"],
    ],
    writes: [{ id: "w1", address: "B3", note: "n", values: [["=SUM(B2:B2)*4"]], before: [[null]] }],
    results: [],
  };

  it("expectCell scores the recalculated value", () => {
    expect(expectCell("B3", 4)(ctx)[0]!.ok).toBe(true);
    expect(expectCell("B3", 5)(ctx)[0]!.ok).toBe(false);
  });

  it("expectFormula requires a live formula containing the fragment", () => {
    expect(expectFormula("B3", "SUM")(ctx)[0]!.ok).toBe(true);
    expect(expectFormula("B2", "SUM")(ctx)[0]!.ok).toBe(false);
  });

  it("expectGrid compares the whole recalculated sheet", () => {
    expect(expectGrid([["Name", "Amount"], ["a", 1], ["b", 4]])(ctx)[0]!.ok).toBe(true);
    expect(expectGrid([["Name", "Amount"], ["a", 2], ["b", 4]])(ctx)[0]!.ok).toBe(false);
  });
});

describe("grid host", () => {
  it("answers reads and applies staged writes at the right anchor", async () => {
    const bench = makeGridHost({ name: "T", rows: [["H"], [1], [2]] });
    const read = await bench.host.readRange("A2:A3", 50);
    expect(read.values).toEqual([[1], [2]]);
    bench.applyWrite({
      id: "w",
      address: "B1",
      note: "",
      values: [["x"], ["y"]],
      before: [],
    });
    expect(bench.grid[0]![1]).toBe("x");
    expect(bench.grid[1]![1]).toBe("y");
    expect(bench.writes).toHaveLength(1);
  });
});

describe("bench runner", () => {
  it("every shipped task passes its own scorer", async () => {
    const results = await runBenchmarks();
    expect(results).toHaveLength(TASKS.length);
    for (const r of results) {
      expect(r.checks.length, `${r.id} has checks`).toBeGreaterThan(0);
      expect(r.passed, `${r.id}: ${JSON.stringify(r.checks.filter((c) => !c.ok))}`).toBe(true);
      expect(r.wallMs).toBeGreaterThanOrEqual(0);
    }
  });

  it("reports failures instead of passing a wrong script", async () => {
    const task = TASKS[0]!;
    const broken = { ...task, providerScript: [[{ name: "propose_write", args: { address: "Z9", values: [[1]] } }], []] };
    const result = await runTask(broken);
    expect(result.passed).toBe(false);
  });
});
