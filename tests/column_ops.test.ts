/**
 * Staged structural column operations (propose_insert_columns / propose_delete_columns).
 */

import { describe, expect, it } from "vitest";
import { TOOL_NAMES, TOOLS } from "../src/model/tools.js";
import {
  createExecutor,
  deleteColumnsValues,
  insertColumnsValues,
  type Host,
  type PendingWrite,
} from "../src/office/executor.js";

const call = (name: string, args: Record<string, unknown> = {}): { id: string; name: string; args: Record<string, unknown> } => ({
  id: "c1",
  name,
  args,
});

function makeExecutor(host: Host) {
  const staged: PendingWrite[] = [];
  const execute = createExecutor({
    host,
    stageWrite: (w) => staged.push(w),
    stageFormat: () => {},
    stageChart: () => {},
    stageSheetRename: () => {},
    stageSheetDelete: () => {},
    stageNote: () => {},
  });
  return { execute, staged };
}

function fakeHost(initialValues: any[][] = []): Host {
  return {
    async getSheetContext() {
      return {
        sheetName: "Sheet1",
        usedRangeAddress: "A1",
        rowCount: initialValues.length,
        columnCount: initialValues[0]?.length ?? 0,
        selectionAddress: null,
        sample: initialValues,
        tables: [],
      };
    },
    async getSheetNames() {
      return ["Sheet1"];
    },
    async readRange(address: string) {
      return { address, values: initialValues, truncated: false, totalRows: initialValues.length };
    },
    async readFormulas(address: string) {
      return { address, formulas: initialValues as any, truncated: false, totalRows: initialValues.length };
    },
    async createTable(address: string, hasHeaders: boolean) {
      throw new Error("not used");
    },
  };
}

const GRID = [
  ["id", "amount"],   // header
  ["a", 10],
  ["b", 20],
  ["c", 30],
];

describe("pure column transforms", () => {
  it("insertColumnsValues shifts columns right without mutating input", () => {
    const out = insertColumnsValues(GRID, 1, 2);
    expect(out[0]).toEqual(["id", null, null, "amount"]);
    expect(out[3]).toEqual(["c", null, null, 30]);
    expect(GRID[0]).toEqual(["id", "amount"]); // input untouched
  });

  it("insertColumnsValues at the left edge inserts before the first column", () => {
    const out = insertColumnsValues(GRID, 0, 1);
    expect(out[0]).toEqual([null, "id", "amount"]);
    expect(out[1]).toEqual([null, "a", 10]);
  });

  it("insertColumnsValues at the end appends blank columns", () => {
    const out = insertColumnsValues(GRID, 2, 3);
    expect(out[0]).toEqual(["id", "amount", null, null, null]);
    expect(out[3]).toEqual(["c", 30, null, null, null]);
  });

  it("deleteColumnsValues removes the inclusive span from every row", () => {
    const WIDE = [
      ["id", "mid", "amount"],
      ["a", "x", 10],
      ["b", "y", 20],
    ];
    const out = deleteColumnsValues(WIDE, 1, 1);
    expect(out).toEqual([
      ["id", "amount"],
      ["a", 10],
      ["b", 20],
    ]);
    expect(WIDE[0]).toEqual(["id", "mid", "amount"]); // input untouched
  });

  it("deleteColumnsValues of a single column keeps neighbours intact", () => {
    const out = deleteColumnsValues(GRID, 0, 0);
    expect(out).toEqual([
      ["amount"],
      [10],
      [20],
      [30],
    ]);
  });
});

describe("propose_insert_columns", () => {
  it("stages a diff with blank columns at the offset", async () => {
    const { execute, staged } = makeExecutor(fakeHost(GRID));
    const res = await execute(call("propose_insert_columns", { address: "A1:B4", atColumn: 1, count: 2 }));
    expect(res.isError).toBeUndefined();
    expect((res.content as any).staged).toBe(true);
    expect((res.content as any).inserted).toBe(2);
    expect(staged.length).toBe(1);
    expect(staged[0]!.values[0]).toEqual(["id", null, null, "amount"]);
    expect(staged[0]!.before).toEqual(GRID);
  });

  it("defaults count to 1", async () => {
    const { execute, staged } = makeExecutor(fakeHost(GRID));
    await execute(call("propose_insert_columns", { address: "A1:B4", atColumn: 0 }));
    expect(staged[0]!.values[0]).toEqual([null, "id", "amount"]);
  });

  it("rejects out-of-bounds atColumn", async () => {
    const { execute, staged } = makeExecutor(fakeHost(GRID));
    const res = await execute(call("propose_insert_columns", { address: "A1:B4", atColumn: 9 }));
    expect(res.isError).toBe(true);
    expect(staged.length).toBe(0);
  });

  it("rejects nonsense count", async () => {
    const { execute, staged } = makeExecutor(fakeHost(GRID));
    const res = await execute(call("propose_insert_columns", { address: "A1:B4", atColumn: 1, count: 0 }));
    expect(res.isError).toBe(true);
    expect(staged.length).toBe(0);
  });
});

describe("propose_delete_columns", () => {
  it("stages a diff with the columns removed", async () => {
    const WIDE = [
      ["id", "mid", "amount"],
      ["a", "x", 10],
    ];
    const { execute, staged } = makeExecutor(fakeHost(WIDE));
    const res = await execute(call("propose_delete_columns", { address: "A1:C2", fromColumn: 1, toColumn: 1 }));
    expect(res.isError).toBeUndefined();
    expect((res.content as any).deleted).toBe(1);
    expect(staged[0]!.values).toEqual([["id", "amount"], ["a", 10]]);
    expect(staged[0]!.before).toEqual(WIDE);
  });

  it("refuses to delete ALL columns of the range", async () => {
    const { execute, staged } = makeExecutor(fakeHost(GRID));
    const res = await execute(call("propose_delete_columns", { address: "A1:B4", fromColumn: 0, toColumn: 1 }));
    expect(res.isError).toBe(true);
    expect(staged.length).toBe(0);
  });

  it("rejects inverted or out-of-range spans", async () => {
    const { execute, staged } = makeExecutor(fakeHost(GRID));
    const inv = await execute(call("propose_delete_columns", { address: "A1:B4", fromColumn: 1, toColumn: 0 }));
    expect(inv.isError).toBe(true);
    const oob = await execute(call("propose_delete_columns", { address: "A1:B4", fromColumn: 1, toColumn: 99 }));
    expect(oob.isError).toBe(true);
    expect(staged.length).toBe(0);
  });
});

describe("tool registration", () => {
  it("both column-op tools are registered in TOOLS", () => {
    expect(TOOL_NAMES).toContain("propose_insert_columns");
    expect(TOOL_NAMES).toContain("propose_delete_columns");
  });
});
