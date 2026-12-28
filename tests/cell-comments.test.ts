/**
 * propose_comment — staged threaded cell comment add/delete (approval flow,
 * undo-safe), mirroring the propose_hyperlink/propose_note pattern.
 */

import { describe, expect, it } from "vitest";
import { TOOL_NAMES, TOOLS } from "../src/model/tools.js";
import {
  createExecutor,
  type AppliedComment,
  type Host,
  type PendingComment,
} from "../src/office/executor.js";

const call = (name: string, args: Record<string, unknown> = {}): { id: string; name: string; args: Record<string, unknown> } => ({
  id: "c1",
  name,
  args,
});

type CommentStore = { text: string | null };

function commentHost(state: CommentStore): Host {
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
    async getComment(_address: string) {
      return { text: state.text };
    },
    async applyComment(pending: PendingComment) {
      const applied: AppliedComment = {
        address: pending.address,
        previousState: { text: state.text },
      };
      state.text = pending.newState.text;
      return applied;
    },
    async revertComment(applied: AppliedComment) {
      state.text = applied.previousState.text;
    },
  };
}

function makeExecutorWithStore(state: CommentStore = { text: null }) {
  const host = commentHost(state);
  const staged: PendingComment[] = [];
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
    stageComment: (c) => staged.push(c),
  });
  return { execute, staged, host, store: state };
}

describe("propose_comment tool schemas", () => {
  it("registers the propose_comment tool", () => {
    expect(TOOL_NAMES).toContain("propose_comment");
  });

  it("requires an address for propose_comment", () => {
    const proposeComment = TOOLS.find((t) => t.function.name === "propose_comment");
    expect(proposeComment?.function.parameters.required).toEqual(["address"]);
  });
});

describe("propose_comment tool", () => {
  it("stages a comment proposal without touching the sheet", async () => {
    const { execute, staged, store } = makeExecutorWithStore();
    const res = await execute(call("propose_comment", { address: "B2", text: "Checked against GL" }));
    expect(res.isError).toBeUndefined();
    expect((res.content as { staged: boolean }).staged).toBe(true);
    expect(staged).toHaveLength(1);
    expect(staged[0]?.address).toBe("B2");
    expect(staged[0]?.newState.text).toBe("Checked against GL");
    expect(staged[0]?.previousState.text).toBeNull();
    expect(staged[0]?.id).toMatch(/^cm\d+$/);
    expect(store.text).toBeNull();
  });

  it("accepts a sheet-qualified single cell", async () => {
    const { execute, staged } = makeExecutorWithStore();
    const res = await execute(call("propose_comment", { address: "Sheet2!B2", text: "x" }));
    expect(res.isError).toBeUndefined();
    expect(staged[0]?.address).toBe("Sheet2!B2");
  });

  it("rejects a range address instead of guessing a cell", async () => {
    const { execute, staged } = makeExecutorWithStore();
    const res = await execute(call("propose_comment", { address: "A1:B2", text: "x" }));
    expect(res.isError).toBe(true);
    expect((res.content as { error: string }).error).toMatch(/one cell/i);
    expect(staged).toHaveLength(0);
  });

  it("requires text unless remove is true", async () => {
    const { execute, staged } = makeExecutorWithStore();
    const missing = await execute(call("propose_comment", { address: "B2" }));
    expect(missing.isError).toBe(true);
    const removeOk = await execute(call("propose_comment", { address: "B2", remove: true }));
    expect(removeOk.isError).toBeUndefined();
    expect(staged[0]?.newState.text).toBeNull();
  });

  it("captures the previous comment for undo", async () => {
    const { execute, staged } = makeExecutorWithStore({ text: "Old comment" });
    await execute(call("propose_comment", { address: "B2", text: "New comment" }));
    expect(staged[0]?.previousState.text).toBe("Old comment");
  });

  it("simulated accept sets the comment and undo removes it when none existed", async () => {
    const { execute, staged, host, store } = makeExecutorWithStore();
    await execute(call("propose_comment", { address: "B2", text: "Fresh" }));
    const applied = await host.applyComment!(staged[0]!);
    expect(store.text).toBe("Fresh");
    expect(applied.previousState.text).toBeNull();
    await host.revertComment!(applied);
    expect(store.text).toBeNull();
  });

  it("simulated replace overwrites and undo restores the prior text", async () => {
    const { execute, staged, host, store } = makeExecutorWithStore({ text: "Old comment" });
    await execute(call("propose_comment", { address: "B2", text: "New comment" }));
    const applied = await host.applyComment!(staged[0]!);
    expect(store.text).toBe("New comment");
    await host.revertComment!(applied);
    expect(store.text).toBe("Old comment");
  });

  it("simulated delete clears the comment and undo restores it", async () => {
    const { execute, staged, host, store } = makeExecutorWithStore({ text: "Keep me" });
    await execute(call("propose_comment", { address: "B2", remove: true }));
    expect(staged[0]?.newState.text).toBeNull();
    const applied = await host.applyComment!(staged[0]!);
    expect(store.text).toBeNull();
    await host.revertComment!(applied);
    expect(store.text).toBe("Keep me");
  });

  it("deleting when no comment exists stages cleanly and applies to null", async () => {
    const { execute, staged, host, store } = makeExecutorWithStore({ text: null });
    const res = await execute(call("propose_comment", { address: "B2", remove: true }));
    expect(res.isError).toBeUndefined();
    expect(staged[0]?.previousState.text).toBeNull();
    const applied = await host.applyComment!(staged[0]!);
    expect(store.text).toBeNull();
    expect(applied.previousState.text).toBeNull();
    // Undo of a delete-on-nothing is also a no-op.
    await host.revertComment!(applied);
    expect(store.text).toBeNull();
  });

  it("fails gracefully when the host does not support comments", async () => {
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
      // Intentionally omit getComment, applyComment, revertComment
    };
    const staged: PendingComment[] = [];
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
      stageComment: (c) => staged.push(c),
    });
    const res = await execute(call("propose_comment", { address: "B2", text: "x" }));
    expect(res.isError).toBe(true);
    expect((res.content as { error: string }).error).toMatch(/does not support/i);
    expect(staged).toHaveLength(0);
  });
});
