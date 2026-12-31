/**
 * propose_data_validation — staged dropdown list / clear (approval flow, undo-safe).
 */

import { describe, expect, it } from "vitest";
import { TOOL_NAMES, TOOLS } from "../src/model/tools.js";
import {
  createExecutor,
  type AppliedDataValidation,
  type DataValidationState,
  type Host,
  type PendingDataValidation,
} from "../src/office/executor.js";

const call = (name: string, args: Record<string, unknown> = {}): { id: string; name: string; args: Record<string, unknown> } => ({
  id: "c1",
  name,
  args,
});

function makeExecutor(host: Host) {
  const staged: PendingDataValidation[] = [];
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
    stageAutoFilter: () => {},
    stageDataValidation: (dv) => staged.push(dv),
  });
  return { execute, staged };
}

/** In-memory data-validation host: tracks one range's dropdown list + allowBlank. */
function validationHost(initial: DataValidationState): Host {
  const state: DataValidationState = { ...initial, items: [...initial.items] };
  const snapshot = (): DataValidationState => ({ ...state, items: [...state.items] });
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
    async getDataValidationState() {
      return snapshot();
    },
    async applyDataValidation(pending: PendingDataValidation): Promise<AppliedDataValidation> {
      const previousState = snapshot();
      if (pending.mode === "list") {
        state.hasList = true;
        state.items = [...pending.items];
        state.allowBlank = pending.allowBlank;
      } else {
        state.hasList = false;
        state.items = [];
        state.allowBlank = false;
      }
      return { address: pending.address, previousState };
    },
    async revertDataValidation(applied: AppliedDataValidation) {
      state.hasList = applied.previousState.hasList;
      state.items = [...applied.previousState.items];
      state.allowBlank = applied.previousState.allowBlank;
    },
  };
}

const EMPTY: DataValidationState = { hasList: false, items: [], allowBlank: false };

describe("propose_data_validation", () => {
  it("is registered in the tool list with address + mode required", () => {
    expect(TOOL_NAMES).toContain("propose_data_validation");
    const schema = TOOLS.find((t) => t.function.name === "propose_data_validation");
    expect(schema?.function.parameters.required).toEqual(["address", "mode"]);
  });

  it("stages a list proposal with the prior state for undo", async () => {
    const host = validationHost(EMPTY);
    const { execute, staged } = makeExecutor(host);
    const res = await execute(
      call("propose_data_validation", {
        address: "B2:B20",
        mode: "list",
        items: ["Open", "In Progress", "Closed"],
        allowBlank: true,
        note: "Status dropdown",
      }),
    );
    expect(res.isError).toBeFalsy();
    expect(staged).toHaveLength(1);
    expect(staged[0]!.mode).toBe("list");
    expect(staged[0]!.address).toBe("B2:B20");
    expect(staged[0]!.items).toEqual(["Open", "In Progress", "Closed"]);
    expect(staged[0]!.allowBlank).toBe(true);
    expect(staged[0]!.note).toBe("Status dropdown");
    expect(staged[0]!.previousState).toEqual(EMPTY);
    expect(JSON.stringify(res.content)).toContain("staged");
  });

  it("stages a clear proposal with the prior list for undo", async () => {
    const prior: DataValidationState = { hasList: true, items: ["Yes", "No"], allowBlank: true };
    const host = validationHost(prior);
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_data_validation", { address: "Sheet2!C2:C10", mode: "clear" }));
    expect(res.isError).toBeFalsy();
    expect(staged[0]!.mode).toBe("clear");
    expect(staged[0]!.items).toEqual([]);
    expect(staged[0]!.previousState).toEqual(prior);
    expect(staged[0]!.note).toContain("Clear data validation");
  });

  it("refuses an invalid range address", async () => {
    const host = validationHost(EMPTY);
    const { execute, staged } = makeExecutor(host);
    for (const bad of ["not-a-range", "A1:B2:C3:D4", "1A:2B", "Sheet1!"]) {
      const res = await execute(call("propose_data_validation", { address: bad, mode: "list", items: ["A"] }));
      expect(res.isError).toBe(true);
      expect(JSON.stringify(res.content)).toContain("not a valid A1-style range");
    }
    expect(staged).toHaveLength(0);
  });

  it("rejects a missing or invalid mode", async () => {
    const host = validationHost(EMPTY);
    const { execute } = makeExecutor(host);
    const missing = await execute(call("propose_data_validation", { address: "B2:B20" }));
    expect(missing.isError).toBe(true);
    expect(JSON.stringify(missing.content)).toContain("mode");
    const wrong = await execute(call("propose_data_validation", { address: "B2:B20", mode: "range" }));
    expect(wrong.isError).toBe(true);
    expect(JSON.stringify(wrong.content)).toContain("mode");
  });

  it("rejects missing, empty, comma-containing, over-long or too many items", async () => {
    const host = validationHost(EMPTY);
    const { execute, staged } = makeExecutor(host);
    const noItems = await execute(call("propose_data_validation", { address: "B2:B20", mode: "list" }));
    expect(noItems.isError).toBe(true);
    const emptyItems = await execute(call("propose_data_validation", { address: "B2:B20", mode: "list", items: [] }));
    expect(emptyItems.isError).toBe(true);
    const comma = await execute(call("propose_data_validation", { address: "B2:B20", mode: "list", items: ["A,B"] }));
    expect(comma.isError).toBe(true);
    expect(JSON.stringify(comma.content)).toContain("commas");
    const blank = await execute(call("propose_data_validation", { address: "B2:B20", mode: "list", items: ["A", "  "] }));
    expect(blank.isError).toBe(true);
    const long = await execute(
      call("propose_data_validation", { address: "B2:B20", mode: "list", items: ["x".repeat(256)] }),
    );
    expect(long.isError).toBe(true);
    const tooMany = await execute(
      call("propose_data_validation", { address: "B2:B20", mode: "list", items: Array.from({ length: 51 }, (_, i) => `v${i}`) }),
    );
    expect(tooMany.isError).toBe(true);
    expect(staged).toHaveLength(0);
  });

  it("fails gracefully on hosts without data-validation support", async () => {
    const host = validationHost(EMPTY);
    const noSupport = { ...host } as Host;
    delete noSupport.getDataValidationState;
    delete noSupport.applyDataValidation;
    delete noSupport.revertDataValidation;
    const { execute, staged } = makeExecutor(noSupport);
    const res = await execute(call("propose_data_validation", { address: "B2:B20", mode: "list", items: ["A"] }));
    expect(res.isError).toBe(true);
    expect(staged).toHaveLength(0);
    expect(JSON.stringify(res.content)).toContain("does not support data validation");
  });

  it("list then revert removes the dropdown when there was none before", async () => {
    const host = validationHost(EMPTY);
    const { execute, staged } = makeExecutor(host);
    await execute(call("propose_data_validation", { address: "B2:B20", mode: "list", items: ["A", "B"] }));
    const applied = await host.applyDataValidation!(staged[0]!);
    expect(await host.getDataValidationState!("B2:B20")).toEqual({ hasList: true, items: ["A", "B"], allowBlank: false });
    await host.revertDataValidation!(applied);
    expect(await host.getDataValidationState!("B2:B20")).toEqual(EMPTY);
  });

  it("list over an existing dropdown then revert restores the old choices", async () => {
    const prior: DataValidationState = { hasList: true, items: ["Yes", "No"], allowBlank: true };
    const host = validationHost(prior);
    const { execute, staged } = makeExecutor(host);
    await execute(call("propose_data_validation", { address: "B2:B20", mode: "list", items: ["Open", "Closed"] }));
    expect(staged[0]!.previousState).toEqual(prior);
    const applied = await host.applyDataValidation!(staged[0]!);
    expect(await host.getDataValidationState!("B2:B20")).toEqual({ hasList: true, items: ["Open", "Closed"], allowBlank: false });
    await host.revertDataValidation!(applied);
    expect(await host.getDataValidationState!("B2:B20")).toEqual(prior);
  });

  it("clear then revert restores a dropdown that was there before", async () => {
    const prior: DataValidationState = { hasList: true, items: ["Low", "Medium", "High"], allowBlank: true };
    const host = validationHost(prior);
    const { execute, staged } = makeExecutor(host);
    await execute(call("propose_data_validation", { address: "B2:B20", mode: "clear" }));
    const applied = await host.applyDataValidation!(staged[0]!);
    expect((await host.getDataValidationState!("B2:B20")).hasList).toBe(false);
    await host.revertDataValidation!(applied);
    expect(await host.getDataValidationState!("B2:B20")).toEqual(prior);
  });
});
