import { describe, it, expect } from "vitest";
import { createExecutor, type Host } from "../src/office/executor.js";
import { TOOL_NAMES } from "../src/model/tools.js";
import type { ToolCall } from "../src/model/tools.js";

function hostWithSheets(names: string[]): Host {
  return {
    async getSheetContext() {
      return {
        sheetName: names[0] ?? "Sheet1",
        usedRangeAddress: null,
        rowCount: 0,
        columnCount: 0,
        selectionAddress: null,
        sample: [],
        tables: [],
      };
    },
    async getSheetNames() {
      return names;
    },
    async readRange(address: string) {
      return { address, values: [], truncated: false, totalRows: 0 };
    },
    async readFormulas(address: string) {
      return { address, formulas: [], truncated: false, totalRows: 0 };
    },
    async createTable(address: string) {
      return { address };
    },
    async addWorksheet(name: string) {
      names.push(name);
    },
    async renameWorksheet(oldName: string, newName: string) {
      const i = names.indexOf(oldName);
      if (i >= 0) names[i] = newName;
    },
    async deleteWorksheet(name: string) {
      const i = names.indexOf(name);
      if (i >= 0) names.splice(i, 1);
    },
  };
}

const call = (name: string, args: Record<string, unknown> = {}): ToolCall => ({ id: "c1", name, args });

const noop = () => {};
const deps = (host: Host, captured: unknown[] = []) => ({
  host,
  stageWrite: noop,
  stageChart: noop,
  stageSheetRename: (p: unknown) => captured.push(p),
  stageSheetDelete: (p: unknown) => captured.push(p),
});

describe("manage_sheets schema", () => {
  it("is a registered tool", () => {
    expect(TOOL_NAMES).toContain("manage_sheets");
  });
});

describe("manage_sheets create", () => {
  it("creates the sheet immediately", async () => {
    const names = ["Sheet1"];
    const ex = createExecutor(deps(hostWithSheets(names)));
    const res = await ex(call("manage_sheets", { action: "create", name: "Summary" }));
    expect(res.isError ?? false).toBe(false);
    expect(names).toEqual(["Sheet1", "Summary"]);
  });

  it("requires a name", async () => {
    const ex = createExecutor(deps(hostWithSheets(["Sheet1"])));
    const res = await ex(call("manage_sheets", { action: "create" }));
    expect(res.isError).toBe(true);
  });
});

describe("manage_sheets rename", () => {
  it("stages a rename proposal without touching the sheet", async () => {
    const names = ["Aug", "Sep"];
    const captured: unknown[] = [];
    const ex = createExecutor(deps(hostWithSheets(names), captured));
    const res = await ex(call("manage_sheets", { action: "rename", name: "Aug", newName: "August" }));
    expect(res.isError ?? false).toBe(false);
    expect((res.content as { staged: boolean }).staged).toBe(true);
    // Sheet untouched until the user approves.
    expect(names).toEqual(["Aug", "Sep"]);
    expect(captured).toHaveLength(1);
    expect(captured[0]).toMatchObject({ oldName: "Aug", newName: "August" });
  });

  it("requires newName", async () => {
    const ex = createExecutor(deps(hostWithSheets(["Sheet1"])));
    const res = await ex(call("manage_sheets", { action: "rename", name: "Sheet1" }));
    expect(res.isError).toBe(true);
  });
});

describe("manage_sheets delete", () => {
  it("stages a delete proposal without touching the sheet", async () => {
    const names = ["Sheet1", "Scratch"];
    const captured: unknown[] = [];
    const ex = createExecutor(deps(hostWithSheets(names), captured));
    const res = await ex(call("manage_sheets", { action: "delete", name: "Scratch" }));
    expect(res.isError ?? false).toBe(false);
    expect((res.content as { staged: boolean }).staged).toBe(true);
    expect(names).toEqual(["Sheet1", "Scratch"]);
    expect(captured).toHaveLength(1);
    expect(captured[0]).toMatchObject({ name: "Scratch" });
  });

  it("refuses to delete the last remaining sheet", async () => {
    const ex = createExecutor(deps(hostWithSheets(["Sheet1"])));
    const res = await ex(call("manage_sheets", { action: "delete", name: "Sheet1" }));
    expect(res.isError).toBe(true);
    expect(JSON.stringify(res.content)).toContain("last remaining sheet");
  });
});

describe("manage_sheets unknown action", () => {
  it("fails cleanly", async () => {
    const ex = createExecutor(deps(hostWithSheets(["Sheet1"])));
    const res = await ex(call("manage_sheets", { action: "duplicate", name: "Sheet1" }));
    expect(res.isError).toBe(true);
  });
});
