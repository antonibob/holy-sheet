/**
 * propose_autofilter — staged AutoFilter apply/clear (approval flow, undo-safe).
 */

import { describe, expect, it } from "vitest";
import { TOOL_NAMES, TOOLS } from "../src/model/tools.js";
import {
  createExecutor,
  type AppliedAutoFilter,
  type Host,
  type PendingAutoFilter,
} from "../src/office/executor.js";

const call = (name: string, args: Record<string, unknown> = {}): { id: string; name: string; args: Record<string, unknown> } => ({
  id: "c1",
  name,
  args,
});

function makeExecutor(host: Host) {
  const staged: PendingAutoFilter[] = [];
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
    stageMerge: () => {},
    stageAutoFilter: (af) => staged.push(af),
  });
  return { execute, staged };
}

/** In-memory AutoFilter host: tracks one boolean for the worksheet. */
function autofilterHost(initiallyApplied: boolean): Host {
  const state = { applied: initiallyApplied };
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
      return { address, values: [], truncated: false, totalRows: 0 };
    },
    async readFormulas(address: string) {
      return { address, formulas: [], truncated: false, totalRows: 0 };
    },
    async createTable(address: string, _hasHeaders: boolean) {
      return { address };
    },
    async getAutoFilterState() {
      return { applied: state.applied };
    },
    async applyAutoFilter(pending: PendingAutoFilter) {
      const applied: AppliedAutoFilter = {
        address: pending.address,
        previousState: { applied: state.applied },
      };
      state.applied = pending.mode === "apply";
      return applied;
    },
    async revertAutoFilter(applied: AppliedAutoFilter) {
      state.applied = applied.previousState.applied;
    },
  };
}

describe("propose_autofilter", () => {
  it("is registered in the tool list", () => {
    expect(TOOL_NAMES).toContain("propose_autofilter");
    const schema = TOOLS.find((t) => t.function.name === "propose_autofilter");
    expect(schema?.function.parameters.required).toEqual(["address", "mode"]);
  });

  it("stages an apply proposal with the prior state for undo", async () => {
    const host = autofilterHost(false);
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_autofilter", { address: "A1:D200", mode: "apply" }));
    expect(res.isError).toBeFalsy();
    expect(staged).toHaveLength(1);
    expect(staged[0]!.mode).toBe("apply");
    expect(staged[0]!.address).toBe("A1:D200");
    expect(staged[0]!.previousState).toEqual({ applied: false });
    expect(JSON.stringify(res.content)).toContain("staged");
  });

  it("stages a clear proposal with the prior state for undo", async () => {
    const host = autofilterHost(true);
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_autofilter", { address: "Sheet2!A1:C10", mode: "clear" }));
    expect(res.isError).toBeFalsy();
    expect(staged[0]!.mode).toBe("clear");
    expect(staged[0]!.previousState).toEqual({ applied: true });
  });

  it("refuses an invalid range address", async () => {
    const host = autofilterHost(false);
    const { execute, staged } = makeExecutor(host);
    for (const bad of ["not-a-range", "A1:B2:C3:D4", "1A:2B", "Sheet1!"]) {
      const res = await execute(call("propose_autofilter", { address: bad, mode: "apply" }));
      expect(res.isError).toBe(true);
      expect(JSON.stringify(res.content)).toContain("not a valid A1-style range");
    }
    expect(staged).toHaveLength(0);
  });

  it("rejects a missing or invalid mode", async () => {
    const host = autofilterHost(false);
    const { execute } = makeExecutor(host);
    const missing = await execute(call("propose_autofilter", { address: "A1:D200" }));
    expect(missing.isError).toBe(true);
    expect(JSON.stringify(missing.content)).toContain("mode");
    const wrong = await execute(call("propose_autofilter", { address: "A1:D200", mode: "toggle" }));
    expect(wrong.isError).toBe(true);
    expect(JSON.stringify(wrong.content)).toContain("mode");
  });

  it("fails gracefully on hosts without AutoFilter support", async () => {
    const host = autofilterHost(false);
    const noFilter = { ...host } as Host;
    delete noFilter.getAutoFilterState;
    delete noFilter.applyAutoFilter;
    delete noFilter.revertAutoFilter;
    const { execute, staged } = makeExecutor(noFilter);
    const res = await execute(call("propose_autofilter", { address: "A1:D200", mode: "apply" }));
    expect(res.isError).toBe(true);
    expect(staged).toHaveLength(0);
    expect(JSON.stringify(res.content)).toContain("does not support AutoFilter");
  });

  it("apply then revert restores the prior AutoFilter state (undo-safe)", async () => {
    const host = autofilterHost(false);
    const { execute, staged } = makeExecutor(host);
    await execute(call("propose_autofilter", { address: "A1:D200", mode: "apply", note: "Filter the ledger" }));
    expect(staged[0]!.note).toBe("Filter the ledger");
    const applied = await host.applyAutoFilter!(staged[0]!);
    expect((await host.getAutoFilterState!("A1:D200")).applied).toBe(true);
    expect(applied.previousState).toEqual({ applied: false });
    await host.revertAutoFilter!(applied);
    expect((await host.getAutoFilterState!("A1:D200")).applied).toBe(false);
  });

  it("clear then revert restores a filter that was on before", async () => {
    const host = autofilterHost(true);
    const { execute, staged } = makeExecutor(host);
    await execute(call("propose_autofilter", { address: "A1:D200", mode: "clear" }));
    const applied = await host.applyAutoFilter!(staged[0]!);
    expect((await host.getAutoFilterState!("A1:D200")).applied).toBe(false);
    await host.revertAutoFilter!(applied);
    expect((await host.getAutoFilterState!("A1:D200")).applied).toBe(true);
  });
});
