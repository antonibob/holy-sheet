/**
 * Staged structural row operations (propose_insert_rows / propose_delete_rows).
 */

import { describe, expect, it } from "vitest";
import { TOOL_NAMES, TOOLS } from "../src/model/tools.js";
import {
  createExecutor,
  deleteRowsValues,
  insertRowsValues,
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

describe("pure row transforms", () => {
  it("insertRowsValues shifts rows below down without mutating input", () => {
    const out = insertRowsValues(GRID, 2, 2);
    expect(out.length).toBe(6);
    expect(out[0]).toEqual(["id", "amount"]);
    expect(out[2]).toEqual([null, null]);
    expect(out[3]).toEqual([null, null]);
    expect(out[4]).toEqual(["b", 20]);
    expect(out[5]).toEqual(["c", 30]);
    expect(GRID.length).toBe(4); // input untouched
  });

  it("insertRowsValues at the top inserts above the header", () => {
    const out = insertRowsValues(GRID, 0, 1);
    expect(out[0]).toEqual([null, null]);
    expect(out[1]).toEqual(["id", "amount"]);
  });

  it("insertRowsValues at the end appends blank rows", () => {
    const out = insertRowsValues(GRID, GRID.length, 3);
    expect(out.length).toBe(7);
    expect(out[3]).toEqual(["c", 30]);
    expect(out[6]).toEqual([null, null]);
  });

  it("deleteRowsValues removes the inclusive span", () => {
    const out = deleteRowsValues(GRID, 1, 2);
    expect(out).toEqual([["id", "amount"], ["c", 30]]);
  });

  it("deleteRowsValues of a single row keeps neighbours intact", () => {
    expect(deleteRowsValues(GRID, 3, 3)).toEqual([
      ["id", "amount"],
      ["a", 10],
      ["b", 20],
    ]);
  });
});

describe("propose_insert_rows", () => {
  it("stages a diff with blank rows at the offset", async () => {
    const { execute, staged } = makeExecutor(fakeHost(GRID));
    const res = await execute(call("propose_insert_rows", { address: "A1:B4", atRow: 2, count: 2 }));
    expect(res.isError).toBeUndefined();
    expect((res.content as any).staged).toBe(true);
    expect((res.content as any).inserted).toBe(2);
    expect(staged.length).toBe(1);
    expect(staged[0]!.values.length).toBe(6);
    expect(staged[0]!.values[2]).toEqual([null, null]);
    expect(staged[0]!.before).toEqual(GRID);
  });

  it("defaults count to 1", async () => {
    const { execute, staged } = makeExecutor(fakeHost(GRID));
    await execute(call("propose_insert_rows", { address: "A1:B4", atRow: 1 }));
    expect((staged[0]!.values.length)).toBe(5);
  });

  it("rejects out-of-bounds atRow", async () => {
    const { execute, staged } = makeExecutor(fakeHost(GRID));
    const res = await execute(call("propose_insert_rows", { address: "A1:B4", atRow: 9 }));
    expect(res.isError).toBe(true);
    expect(staged.length).toBe(0);
  });

  it("rejects nonsense count", async () => {
    const { execute, staged } = makeExecutor(fakeHost(GRID));
    const res = await execute(call("propose_insert_rows", { address: "A1:B4", atRow: 1, count: 0 }));
    expect(res.isError).toBe(true);
    expect(staged.length).toBe(0);
  });
});

describe("propose_delete_rows", () => {
  it("stages a diff with the rows removed", async () => {
    const { execute, staged } = makeExecutor(fakeHost(GRID));
    const res = await execute(call("propose_delete_rows", { address: "A1:B4", fromRow: 1, toRow: 2 }));
    expect(res.isError).toBeUndefined();
    expect((res.content as any).deleted).toBe(2);
    expect(staged[0]!.values).toEqual([["id", "amount"], ["c", 30]]);
    expect(staged[0]!.before).toEqual(GRID);
  });

  it("refuses to delete the header row", async () => {
    const { execute, staged } = makeExecutor(fakeHost(GRID));
    const res = await execute(call("propose_delete_rows", { address: "A1:B4", fromRow: 0, toRow: 1 }));
    expect(res.isError).toBe(true);
    expect(staged.length).toBe(0);
  });

  it("rejects inverted or out-of-range spans", async () => {
    const { execute, staged } = makeExecutor(fakeHost(GRID));
    const inv = await execute(call("propose_delete_rows", { address: "A1:B4", fromRow: 2, toRow: 1 }));
    expect(inv.isError).toBe(true);
    const oob = await execute(call("propose_delete_rows", { address: "A1:B4", fromRow: 1, toRow: 99 }));
    expect(oob.isError).toBe(true);
    expect(staged.length).toBe(0);
  });

  it("header-only range cannot delete anything", async () => {
    const { execute, staged } = makeExecutor(fakeHost([["id", "amount"]]));
    const res = await execute(call("propose_delete_rows", { address: "A1:B1", fromRow: 1, toRow: 1 }));
    expect(res.isError).toBe(true);
    expect(staged.length).toBe(0);
  });
});

describe("tool registration", () => {
  it("both row-op tools are registered in TOOLS", () => {
    expect(TOOL_NAMES).toContain("propose_insert_rows");
    expect(TOOL_NAMES).toContain("propose_delete_rows");
  });
});
