/**
 * propose_freeze_panes — staged freeze/unfreeze of worksheet panes
 * (approval flow, undo-safe like every other staged proposal).
 */

import { describe, expect, it } from "vitest";
import { TOOL_NAMES, TOOLS, SYSTEM_PROMPT } from "../src/model/tools.js";
import { createExecutor, type FreezeState, type Host, type PendingFreezePanes } from "../src/office/executor.js";

const call = (name: string, args: Record<string, unknown> = {}): { id: string; name: string; args: Record<string, unknown> } => ({
  id: "c1",
  name,
  args,
});

function makeExecutor(host: Host) {
  const staged: PendingFreezePanes[] = [];
  const execute = createExecutor({
    host,
    stageWrite: () => {},
    stageFormat: () => {},
    stageChart: () => {},
    stageSheetRename: () => {},
    stageSheetDelete: () => {},
    stageNote: () => {},
    stageFreezePanes: (f) => staged.push(f),
  });
  return { execute, staged };
}

function fakeHost(initial: FreezeState = { frozen: false, frozenRows: 0, frozenColumns: 0 }) {
  const applied: Array<[number, number]> = [];
  const host: Host = {
    async getSheetContext() {
      return {
        sheetName: "Sheet1",
        usedRangeAddress: "A1",
        rowCount: 0,
        columnCount: 0,
        selectionAddress: null,
        sample: [],
        tables: [],
      };
    },
    async getSheetNames() {
      return ["Sheet1"];
    },
    async readRange(address: string) {
      return { address, values: [], truncated: false, totalRows: 0 };
    },
    async readFormulas(address: string) {
      return { address, formulas: [], truncated: false, totalRows: 0 };
    },
    async createTable(address: string, hasHeaders: boolean) {
      return { address };
    },
    async getFreezePanes() {
      return initial;
    },
    async setFreezePanes(rows: number, cols: number) {
      applied.push([rows, cols]);
    },
  };
  return { host, applied };
}

describe("propose_freeze_panes", () => {
  it("is in the tool schema with only address required", () => {
    expect(TOOL_NAMES).toContain("propose_freeze_panes");
    const tool = TOOLS.find((t) => t.function.name === "propose_freeze_panes")!;
    expect(tool.function.parameters.required).toEqual(["address"]);
    expect(Object.keys(tool.function.parameters.properties).sort()).toEqual(["address", "note", "unfreeze"]);
  });

  it("freezing at B2 stages 1 frozen row and 1 frozen column", async () => {
    const { host, applied } = fakeHost();
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_freeze_panes", { address: "B2" }));
    expect(res.isError).toBeUndefined();
    expect(res.content).toMatchObject({
      staged: true,
      address: "B2",
      unfreeze: false,
      frozenRows: 1,
      frozenColumns: 1,
    });
    expect(staged.length).toBe(1);
    expect(staged[0]!.previousState).toEqual({ frozen: false, frozenRows: 0, frozenColumns: 0 });
    expect(staged[0]!.newState).toEqual({ frozen: true, frozenRows: 1, frozenColumns: 1 });
    expect(applied.length).toBe(0); // staged only — nothing applied yet
  });

  it("sheet-qualified and multi-letter addresses resolve row/column counts", async () => {
    const { host } = fakeHost();
    const { execute, staged } = makeExecutor(host);
    await execute(call("propose_freeze_panes", { address: "Sheet2!C10" }));
    expect(staged[0]!.newState).toEqual({ frozen: true, frozenRows: 9, frozenColumns: 2 });
  });

  it("unfreeze: true stages an all-zero state and keeps the address optional-shape", async () => {
    const { host } = fakeHost({ frozen: true, frozenRows: 1, frozenColumns: 1 });
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_freeze_panes", { address: "A1", unfreeze: true }));
    expect(res.isError).toBeUndefined();
    expect(res.content).toMatchObject({ staged: true, unfreeze: true, frozenRows: 0, frozenColumns: 0 });
    expect(staged[0]!.newState).toEqual({ frozen: false, frozenRows: 0, frozenColumns: 0 });
    expect(staged[0]!.previousState).toEqual({ frozen: true, frozenRows: 1, frozenColumns: 1 });
  });

  it("a range instead of a single cell is refused", async () => {
    const { host } = fakeHost();
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_freeze_panes", { address: "A1:B2" }));
    expect(res.isError).toBe(true);
    expect(staged.length).toBe(0);
  });

  it("missing address is an error and stages nothing", async () => {
    const { host } = fakeHost();
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_freeze_panes", {}));
    expect(res.isError).toBe(true);
    expect(staged.length).toBe(0);
  });

  it("a host without pane support fails gracefully and stages nothing", async () => {
    const { host } = fakeHost();
    delete (host as Partial<Host>).getFreezePanes;
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_freeze_panes", { address: "B2" }));
    expect(res.isError).toBe(true);
    expect(staged.length).toBe(0);
  });

  it("custom note is honored; default note names the anchor", async () => {
    const { host } = fakeHost();
    const { execute, staged } = makeExecutor(host);
    await execute(call("propose_freeze_panes", { address: "B2" }));
    expect(staged[0]!.note).toBe("Freeze panes above and left of B2");
    await execute(call("propose_freeze_panes", { address: "B2", note: "Keep header row visible" }));
    expect(staged[1]!.note).toBe("Keep header row visible");
  });

  it("system prompt documents the freeze tool and the steps label exists", async () => {
    expect(SYSTEM_PROMPT).toContain("propose_freeze_panes");
    const { toolLabel } = await import("../src/taskpane/steps.js");
    expect(toolLabel("propose_freeze_panes", { address: "B2" })).toContain("B2");
  });
});
