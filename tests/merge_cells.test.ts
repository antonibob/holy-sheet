/**
 * propose_merge_range — staged merge/unmerge of a range (approval flow, undo-safe).
 */

import { describe, expect, it } from "vitest";
import { TOOL_NAMES, TOOLS } from "../src/model/tools.js";
import {
  createExecutor,
  type AppliedMerge,
  type Host,
  type PendingMerge,
} from "../src/office/executor.js";

const call = (name: string, args: Record<string, unknown> = {}): { id: string; name: string; args: Record<string, unknown> } => ({
  id: "c1",
  name,
  args,
});

function makeExecutor(host: Host) {
  const staged: PendingMerge[] = [];
  const execute = createExecutor({
    host,
    stageWrite: () => {},
    stageFormat: () => {},
    stageChart: () => {},
    stageSheetRename: () => {},
    stageSheetDelete: () => {},
    stageNote: () => {},
    stageFreezePanes: () => {},
    stageHyperlink: () => {},
    stageComment: () => {},
    stageMerge: (m) => staged.push(m),
  });
  return { execute, staged };
}

/** In-memory merge-state host: tracks one boolean per range address. */
function mergeHost(initialMerged: boolean, values: (string | number | null)[][] = []): Host {
  const state = { merged: initialMerged };
  return {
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
      return { address, values, truncated: false, totalRows: values.length };
    },
    async readFormulas(address: string) {
      return { address, formulas: [], truncated: false, totalRows: 0 };
    },
    async createTable(address: string, _hasHeaders: boolean) {
      return { address };
    },
    async getMergeState() {
      return { merged: state.merged };
    },
    async applyMerge(pending: PendingMerge) {
      const applied: AppliedMerge = {
        address: pending.address,
        previousState: { merged: state.merged },
      };
      state.merged = pending.mode === "merge";
      return applied;
    },
    async revertMerge(applied: AppliedMerge) {
      state.merged = applied.previousState.merged;
    },
  };
}

describe("propose_merge_range", () => {
  it("is registered in the tool list", () => {
    expect(TOOL_NAMES).toContain("propose_merge_range");
    const schema = TOOLS.find((t) => t.function.name === "propose_merge_range");
    expect(schema?.function.parameters.required).toEqual(["address", "mode"]);
  });

  it("stages a merge proposal when all non-top-left cells are empty", async () => {
    const host = mergeHost(false, [["Title", null, null]]);
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_merge_range", { address: "A1:C1", mode: "merge" }));
    expect(res.isError).toBeFalsy();
    expect(staged).toHaveLength(1);
    expect(staged[0]!.mode).toBe("merge");
    expect(staged[0]!.address).toBe("A1:C1");
    expect(staged[0]!.previousState).toEqual({ merged: false });
  });

  it("stages an unmerge proposal with the prior merged state for undo", async () => {
    const host = mergeHost(true);
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_merge_range", { address: "A1:B2", mode: "unmerge" }));
    expect(res.isError).toBeFalsy();
    expect(staged[0]!.mode).toBe("unmerge");
    expect(staged[0]!.previousState).toEqual({ merged: true });
  });

  it("refuses a merge that would discard non-empty cells outside the top-left", async () => {
    const host = mergeHost(false, [["Title", "Subtitle", null]]);
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_merge_range", { address: "A1:C1", mode: "merge" }));
    expect(res.isError).toBe(true);
    expect(staged).toHaveLength(0);
    expect(JSON.stringify(res.content)).toContain("non-empty");
  });

  it("rejects a missing or invalid mode", async () => {
    const host = mergeHost(false);
    const { execute } = makeExecutor(host);
    const res = await execute(call("propose_merge_range", { address: "A1:B2" }));
    expect(res.isError).toBe(true);
    expect(JSON.stringify(res.content)).toContain("mode");
  });

  it("fails gracefully on hosts without merge support", async () => {
    const host = mergeHost(false);
    const noMerge = { ...host } as Host;
    delete noMerge.getMergeState;
    delete noMerge.applyMerge;
    delete noMerge.revertMerge;
    const { execute, staged } = makeExecutor(noMerge);
    const res = await execute(call("propose_merge_range", { address: "A1:B2", mode: "merge" }));
    expect(res.isError).toBe(true);
    expect(staged).toHaveLength(0);
    expect(JSON.stringify(res.content)).toContain("does not support merge");
  });

  it("apply then revert restores the prior merge state (undo-safe)", async () => {
    const host = mergeHost(false);
    const { execute, staged } = makeExecutor(host);
    await execute(call("propose_merge_range", { address: "A1:C1", mode: "merge", note: "Merge header" }));
    expect(staged[0]!.note).toBe("Merge header");
    const applied = await host.applyMerge!(staged[0]!);
    expect((await host.getMergeState!("A1:C1")).merged).toBe(true);
    await host.revertMerge!(applied);
    expect((await host.getMergeState!("A1:C1")).merged).toBe(false);
  });
});
