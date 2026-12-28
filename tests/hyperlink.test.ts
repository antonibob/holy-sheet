/**
 * propose_hyperlink — staged hyperlink setting/removal (approval flow, undo-safe).
 */

import { describe, expect, it } from "vitest";
import { TOOL_NAMES, TOOLS } from "../src/model/tools.js";
import {
  createExecutor,
  type AppliedHyperlink,
  type Host,
  type PendingHyperlink,
} from "../src/office/executor.js";

const call = (name: string, args: Record<string, unknown> = {}): { id: string; name: string; args: Record<string, unknown> } => ({
  id: "c1",
  name,
  args,
});

function makeExecutor(host: Host) {
  const staged: PendingHyperlink[] = [];
  const execute = createExecutor({
    host,
    stageWrite: () => {},
    stageFormat: () => {},
    stageChart: () => {},
    stageSheetRename: () => {},
    stageSheetDelete: () => {},
    stageNote: () => {},
    stageFreezePanes: () => {},
    stageHyperlink: (h) => staged.push(h),
  });
  return { execute, staged };
}

type LinkState = { url: string | null; text: string | null };

function minimalHost(state: LinkState): Host {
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
    async getHyperlink(_address: string) {
      return state;
    },
    async applyHyperlink(pending: PendingHyperlink) {
      const applied: AppliedHyperlink = {
        address: pending.address,
        previousState: { url: state.url, text: state.text },
      };
      state.url = pending.newState.url;
      state.text = pending.newState.text;
      return applied;
    },
    async revertHyperlink(applied: AppliedHyperlink) {
      state.url = applied.previousState.url;
      state.text = applied.previousState.text;
    },
  };
}

function makeExecutorWithMutableHost() {
  const appliedState: LinkState = { url: null, text: null };
  const host = minimalHost(appliedState);
  const { execute, staged } = makeExecutor(host);
  return { execute, staged, host, getAppliedState: () => appliedState };
}

describe("propose_hyperlink tool schemas", () => {
  it("registers the propose_hyperlink tool", () => {
    expect(TOOL_NAMES).toContain("propose_hyperlink");
  });

  it("requires an address for propose_hyperlink", () => {
    const proposeHyperlink = TOOLS.find((t) => t.function.name === "propose_hyperlink");
    expect(proposeHyperlink?.function.parameters.required).toEqual(["address"]);
  });
});

describe("propose_hyperlink tool", () => {
  it("stages a hyperlink proposal without touching the sheet", async () => {
    const { execute, staged, getAppliedState } = makeExecutorWithMutableHost();
    const res = await execute(call("propose_hyperlink", { address: "B2", url: "http://example.com" }));
    expect(res.isError).toBeUndefined();
    expect((res.content as { staged: boolean }).staged).toBe(true);
    expect(staged).toHaveLength(1);
    expect(staged[0]?.address).toBe("B2");
    expect(staged[0]?.newState.url).toBe("http://example.com");
    expect(staged[0]?.newState.text).toBe("http://example.com");
    expect(staged[0]?.previousState.url).toBeNull();
    expect(staged[0]?.id).toMatch(/^h\d+$/);
    expect(getAppliedState().url).toBeNull();
  });

  it("accepts a sheet-qualified single cell", async () => {
    const { execute, staged } = makeExecutorWithMutableHost();
    const res = await execute(call("propose_hyperlink", { address: "Sheet2!B2", url: "http://example.com" }));
    expect(res.isError).toBeUndefined();
    expect(staged[0]?.address).toBe("Sheet2!B2");
  });

  it("uses provided display text when given", async () => {
    const { execute, staged } = makeExecutorWithMutableHost();
    await execute(call("propose_hyperlink", { address: "B2", url: "http://example.com", text: "Example" }));
    expect(staged[0]?.newState.text).toBe("Example");
  });

  it("rejects a range address instead of guessing a cell", async () => {
    const { execute, staged } = makeExecutorWithMutableHost();
    const res = await execute(call("propose_hyperlink", { address: "A1:B2", url: "http://example.com" }));
    expect(res.isError).toBe(true);
    expect((res.content as { error: string }).error).toMatch(/one cell/i);
    expect(staged).toHaveLength(0);
  });

  it("requires url unless remove is true", async () => {
    const { execute, staged } = makeExecutorWithMutableHost();
    const missing = await execute(call("propose_hyperlink", { address: "B2" }));
    expect(missing.isError).toBe(true);
    const removeOk = await execute(call("propose_hyperlink", { address: "B2", remove: true }));
    expect(removeOk.isError).toBeUndefined();
    expect(staged[0]?.newState.url).toBeNull();
  });

  it("captures the previous hyperlink for undo", async () => {
    const staged: PendingHyperlink[] = [];
    const hostWithLink = minimalHost({ url: "http://old.example", text: "Old" });
    const exec = createExecutor({
      host: hostWithLink,
      stageWrite: () => {},
      stageFormat: () => {},
      stageChart: () => {},
      stageSheetRename: () => {},
      stageSheetDelete: () => {},
      stageNote: () => {},
      stageFreezePanes: () => {},
      stageHyperlink: (h) => staged.push(h),
    });
    const res = await exec(call("propose_hyperlink", { address: "B2", url: "http://example.com" }));
    expect(res.isError).toBeUndefined();
    expect(staged[0]?.previousState.url).toBe("http://old.example");
    expect(staged[0]?.previousState.text).toBe("Old");
  });

  it("simulated accept sets the link and undo restores the previous state", async () => {
    const { execute, staged, host, getAppliedState } = makeExecutorWithMutableHost();
    await execute(call("propose_hyperlink", { address: "B2", url: "http://example.com", text: "Example" }));
    const pending = staged[0]!;
    // User accepts: the card flow applies via the host.
    const applied = await host.applyHyperlink!(pending);
    expect(getAppliedState().url).toBe("http://example.com");
    expect(getAppliedState().text).toBe("Example");
    // User hits Undo: revert puts the previous state back.
    await host.revertHyperlink!(applied);
    expect(getAppliedState().url).toBeNull();
    expect(getAppliedState().text).toBeNull();
  });

  it("simulated remove clears the link and undo restores it", async () => {
    const { execute, staged, host, getAppliedState } = makeExecutorWithMutableHost();
    getAppliedState().url = "http://example.com";
    getAppliedState().text = "Example";
    await execute(call("propose_hyperlink", { address: "B2", remove: true }));
    const pending = staged[0]!;
    expect(pending.newState.url).toBeNull();
    const applied = await host.applyHyperlink!(pending);
    expect(getAppliedState().url).toBeNull();
    await host.revertHyperlink!(applied);
    expect(getAppliedState().url).toBe("http://example.com");
    expect(getAppliedState().text).toBe("Example");
  });

  it("fails gracefully when host does not support hyperlinks", async () => {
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
      async createTable(address: string, _hasHeaders: boolean) {
        return { address };
      },
      // Intentionally omit getHyperlink, applyHyperlink, revertHyperlink
    };
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_hyperlink", { address: "B2", url: "http://example.com" }));
    expect(res.isError).toBe(true);
    expect((res.content as { error: string }).error).toMatch(/does not support/i);
    expect(staged).toHaveLength(0);
  });
});
