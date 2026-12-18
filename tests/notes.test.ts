/**
 * Cell notes (roadmap).
 *
 * read_notes reads plain-text notes off a range; propose_note stages a note on
 * one cell through the same approve-then-apply flow as every other write. The
 * apply/revert capture is pure (a Map store) so it tests without an Office host.
 */

import { describe, expect, it } from "vitest";
import { TOOL_NAMES, TOOLS } from "../src/model/tools.js";
import {
  applyNoteToStore,
  createExecutor,
  revertNoteInStore,
  type CellNote,
  type Host,
  type PendingNote,
} from "../src/office/executor.js";

const call = (name: string, args: Record<string, unknown> = {}): { id: string; name: string; args: Record<string, unknown> } => ({
  id: "c1",
  name,
  args,
});

function fakeHost(notes: CellNote[] = [], opts: { readNotes?: boolean } = {}) {
  const host: Host = {
    async getSheetContext() {
      throw new Error("not used by the notes tools");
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
    async createTable(address: string) {
      return { address };
    },
  };
  if (opts.readNotes !== false) {
    host.readNotes = async (address: string) => ({ address, notes });
  }
  return host;
}

function makeExecutor(host: Host) {
  const staged: PendingNote[] = [];
  const execute = createExecutor({
    host,
    stageWrite: () => {},
    stageChart: () => {},
    stageNote: (n) => staged.push(n),
  });
  return { execute, staged };
}

describe("note tool schemas", () => {
  it("registers both note tools", () => {
    expect(TOOL_NAMES).toContain("read_notes");
    expect(TOOL_NAMES).toContain("propose_note");
  });

  it("requires an address for read_notes and address+text for propose_note", () => {
    const readNotes = TOOLS.find((t) => t.function.name === "read_notes");
    const proposeNote = TOOLS.find((t) => t.function.name === "propose_note");
    expect(readNotes?.function.parameters.required).toEqual(["address"]);
    expect(proposeNote?.function.parameters.required).toEqual(["address", "text"]);
  });
});

describe("read_notes tool", () => {
  it("returns notes with their cell addresses", async () => {
    const { execute } = makeExecutor(
      fakeHost([{ cell: "Sheet1!B2", text: "Verified against GL" }]),
    );
    const res = await execute(call("read_notes", { address: "A1:C10" }));
    expect(res.isError).toBeUndefined();
    const c = res.content as { count: number; notes: CellNote[] };
    expect(c.count).toBe(1);
    expect(c.notes[0]).toEqual({ cell: "Sheet1!B2", text: "Verified against GL" });
  });

  it("tolerates a range with no notes", async () => {
    const { execute } = makeExecutor(fakeHost([]));
    const res = await execute(call("read_notes", { address: "A1:C10" }));
    expect(res.isError).toBeUndefined();
    const c = res.content as { count: number; notes: unknown[]; note?: string };
    expect(c.count).toBe(0);
    expect(c.notes).toEqual([]);
    expect(c.note).toMatch(/no cell notes/i);
  });

  it("fails gracefully when the host cannot read notes", async () => {
    const { execute } = makeExecutor(fakeHost([], { readNotes: false }));
    const res = await execute(call("read_notes", { address: "A1:C10" }));
    expect(res.isError).toBe(true);
    expect((res.content as { error: string }).error).toMatch(/does not support/i);
  });

  it("requires an address", async () => {
    const { execute } = makeExecutor(fakeHost());
    const res = await execute(call("read_notes", {}));
    expect(res.isError).toBe(true);
  });
});

describe("propose_note tool", () => {
  it("stages a note proposal without touching the sheet", async () => {
    const { execute, staged } = makeExecutor(fakeHost());
    const res = await execute(call("propose_note", { address: "B2", text: "Checked 12 May" }));
    expect(res.isError).toBeUndefined();
    expect((res.content as { staged: boolean }).staged).toBe(true);
    expect(staged).toHaveLength(1);
    expect(staged[0]).toMatchObject({ address: "B2", text: "Checked 12 May" });
    expect(staged[0]?.id).toMatch(/^n\d+$/);
  });

  it("accepts a sheet-qualified single cell", async () => {
    const { execute, staged } = makeExecutor(fakeHost());
    const res = await execute(call("propose_note", { address: "Sheet2!B2", text: "x" }));
    expect(res.isError).toBeUndefined();
    expect(staged[0]?.address).toBe("Sheet2!B2");
  });

  it("rejects a range address instead of guessing a cell", async () => {
    const { execute, staged } = makeExecutor(fakeHost());
    const res = await execute(call("propose_note", { address: "A1:B2", text: "x" }));
    expect(res.isError).toBe(true);
    expect((res.content as { error: string }).error).toMatch(/one cell/i);
    expect(staged).toHaveLength(0);
  });

  it("fails without text or address", async () => {
    const { execute, staged } = makeExecutor(fakeHost());
    expect((await execute(call("propose_note", { text: "x" }))).isError).toBe(true);
    expect((await execute(call("propose_note", { address: "B2" }))).isError).toBe(true);
    expect(staged).toHaveLength(0);
  });
});

describe("note apply/revert (in-memory store)", () => {
  it("applies a note, capturing the prior text for undo", () => {
    const store = new Map<string, string>([["B2", "Old note"]]);
    const applied = applyNoteToStore({ id: "n1", address: "B2", text: "New note" }, store);
    expect(applied).toEqual({ address: "B2", prior: "Old note" });
    expect(store.get("B2")).toBe("New note");
  });

  it("reports null prior when the cell had no note", () => {
    const store = new Map<string, string>();
    const applied = applyNoteToStore({ id: "n1", address: "C3", text: "Fresh" }, store);
    expect(applied.prior).toBeNull();
    expect(store.get("C3")).toBe("Fresh");
  });

  it("revert restores the prior note", () => {
    const store = new Map<string, string>([["B2", "Old note"]]);
    const applied = applyNoteToStore({ id: "n1", address: "B2", text: "New note" }, store);
    revertNoteInStore(applied, store);
    expect(store.get("B2")).toBe("Old note");
  });

  it("revert removes a note that did not exist before", () => {
    const store = new Map<string, string>();
    const applied = applyNoteToStore({ id: "n1", address: "C3", text: "Fresh" }, store);
    revertNoteInStore(applied, store);
    expect(store.has("C3")).toBe(false);
  });
});
