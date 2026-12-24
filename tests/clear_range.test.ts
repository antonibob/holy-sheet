/**
 * propose_clear_range — staged contents clear (values + formulas -> empty),
 * formatting/notes untouched by construction (value-channel only).
 */

import { describe, expect, it } from "vitest";
import { TOOL_NAMES, TOOLS, SYSTEM_PROMPT } from "../src/model/tools.js";
import { createExecutor, type Host, type PendingWrite } from "../src/office/executor.js";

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

function fakeHost(initialValues: any[][] = []) {
  const host: Host = {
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
  return host;
}

describe("propose_clear_range", () => {
  it("is in the tool schema with only address required", () => {
    expect(TOOL_NAMES).toContain("propose_clear_range");
    const tool = TOOLS.find((t) => t.function.name === "propose_clear_range")!;
    expect(tool.function.parameters.required).toEqual(["address"]);
    expect(Object.keys(tool.function.parameters.properties).sort()).toEqual(["address", "note"]);
  });

  it("stages a clear: every cell null, before preserved, count of non-empty cells", async () => {
    const host = fakeHost([["a", 1], [null, ""]]);
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_clear_range", { address: "A1:B2" }));
    expect(res.isError).toBeUndefined();
    expect(res.content).toMatchObject({
      staged: true,
      address: "A1:B2",
      clearedCount: 2,
    });
    expect(staged.length).toBe(1);
    const write = staged[0]!;
    expect(write.address).toBe("A1:B2");
    expect(write.values).toEqual([[null, null], [null, null]]);
    expect(write.before).toEqual([["a", 1], [null, ""]]);
    expect(write.note).toBe("Clear contents of A1:B2");
  });

  it("reports formulas as contents too (formula cells count as non-empty)", async () => {
    const host = fakeHost([["=SUM(A1:A9)", null]]);
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_clear_range", { address: "A1:B1" }));
    expect(res.content).toMatchObject({ clearedCount: 1 });
    const write = staged[0]!;
    expect(write.before).toEqual([["=SUM(A1:A9)", null]]);
    expect(write.values).toEqual([[null, null]]);
  });

  it("custom note is honored", async () => {
    const host = fakeHost([["x"]]);
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_clear_range", { address: "A1:A1", note: "Wipe scratch area" }));
    expect(res.isError).toBeUndefined();
    expect(staged[0]!.note).toBe("Wipe scratch area");
  });

  it("all-empty range still stages with clearedCount 0", async () => {
    const host = fakeHost([[null, null]]);
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_clear_range", { address: "A1:B1" }));
    expect(res.content).toMatchObject({ staged: true, clearedCount: 0 });
    expect(staged.length).toBe(1);
  });

  it("missing address is an error and stages nothing", async () => {
    const host = fakeHost([["x"]]);
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_clear_range", {}));
    expect(res.isError).toBe(true);
    expect(staged.length).toBe(0);
  });

  it("system prompt documents the clear tool", () => {
    expect(SYSTEM_PROMPT).toContain("propose_clear_range");
  });
});
