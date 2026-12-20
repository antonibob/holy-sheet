/**
 * Find-and-replace tool.
 */

import { describe, expect, it } from "vitest";
import { TOOL_NAMES, TOOLS } from "../src/model/tools.js";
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

function fakeHost(initialValues: any[][] = [], opts: { sheetName?: string } = {}) {
  const host: Host = {
    async getSheetContext() {
      return {
        sheetName: opts.sheetName ?? "Sheet1",
        usedRangeAddress: "A1",
        rowCount: initialValues.length,
        columnCount: initialValues[0]?.length ?? 0,
        selectionAddress: null,
        sample: initialValues,
        tables: [],
      };
    },
    async getSheetNames() {
      return [opts.sheetName ?? "Sheet1"];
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

describe("propose_replace", () => {
  it("no-match returns 0 staged", async () => {
    const host = fakeHost([["hello", "world"], ["foo", "bar"]]);
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_replace", {
      address: "A1:B2",
      findText: "xyz",
      replaceText: "123",
    }));
    expect(res.isError).toBeUndefined();
    const content = res.content as any;
    expect(content).toMatchObject({
      staged: true,
      address: "A1:B2",
      matchCount: 0,
    });
    expect(staged.length).toBe(1);
    const write = staged[0]!;
    expect(write.address).toBe("A1:B2");
    expect(write.values).toEqual([["hello", "world"], ["foo", "bar"]]);
    expect(write.before).toEqual([["hello", "world"], ["foo", "bar"]]);
  });

  it("case-insensitive default", async () => {
    const host = fakeHost([["Hello", "world"], ["foo", "Bar"]]);
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_replace", {
      address: "A1:B2",
      findText: "hello",
      replaceText: "hi",
    }));
    expect(res.isError).toBeUndefined();
    const content = res.content as any;
    expect(content).toMatchObject({
      staged: true,
      address: "A1:B2",
      matchCount: 1,
    });
    expect(staged.length).toBe(1);
    const write = staged[0]!;
    expect(write.address).toBe("A1:B2");
    expect(write.values).toEqual([["hi", "world"], ["foo", "Bar"]]);
    expect(write.before).toEqual([["Hello", "world"], ["foo", "Bar"]]);
  });

  it("matchCase honored", async () => {
    const host = fakeHost([["Hello", "world"], ["foo", "Bar"]]);
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_replace", {
      address: "A1:B2",
      findText: "hello",
      replaceText: "hi",
      matchCase: true,
    }));
    expect(res.isError).toBeUndefined();
    const content = res.content as any;
    expect(content).toMatchObject({
      staged: true,
      address: "A1:B2",
      matchCount: 0,
    });
    expect(staged.length).toBe(1);
    const write = staged[0]!;
    expect(write.values).toEqual([["Hello", "world"], ["foo", "Bar"]]);
    expect(write.before).toEqual([["Hello", "world"], ["foo", "Bar"]]);
  });

  it("matchEntireCell honored", async () => {
    const host = fakeHost([["Hello", "world"], ["Hello", "Bar"]]);
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_replace", {
      address: "A1:B2",
      findText: "Hello",
      replaceText: "Hi",
      matchEntireCell: true,
    }));
    expect(res.isError).toBeUndefined();
    const content = res.content as any;
    expect(content).toMatchObject({
      staged: true,
      address: "A1:B2",
      matchCount: 2,
    });
    expect(staged.length).toBe(1);
    const write = staged[0]!;
    expect(write.values).toEqual([["Hi", "world"], ["Hi", "Bar"]]);
    expect(write.before).toEqual([["Hello", "world"], ["Hello", "Bar"]]);
  });

  it("substring replace keeps surrounding text (matchEntireCell false)", async () => {
    const host = fakeHost([["foo bar"], ["barfoo"], ["bar"]]);
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_replace", {
      address: "A1:A3",
      findText: "foo",
      replaceText: "baz",
    }));
    expect(res.isError).toBeUndefined();
    const content = res.content as any;
    expect(content.matchCount).toBe(2);
    const write = staged[0]!;
    expect(write.values).toEqual([["baz bar"], ["barbaz"], ["bar"]]);
  });

  it("regex metacharacters in findText are literal", async () => {
    const host = fakeHost([["a.b"], ["axb"]]);
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_replace", {
      address: "A1:A2",
      findText: "a.b",
      replaceText: "X",
    }));
    expect(res.isError).toBeUndefined();
    const content = res.content as any;
    expect(content.matchCount).toBe(1);
    expect(staged[0]!.values).toEqual([["X"], ["axb"]]);
  });

  it("$-sequences in replaceText are literal", async () => {
    const host = fakeHost([["price x"], ["keep"]]);
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_replace", {
      address: "A1:A2",
      findText: "x",
      replaceText: "$& $100",
    }));
    expect(res.isError).toBeUndefined();
    const content = res.content as any;
    expect(content.matchCount).toBe(1);
    expect(staged[0]!.values).toEqual([["price $& $100"], ["keep"]]);
  });

  it("numbers/formulas preserved for unchanged cells", async () => {
    const host = fakeHost([
      [123, "=SUM(A1:B1)", "hello"],
      [456, "world", 789],
    ]);
    const { execute, staged } = makeExecutor(host);
    const res = await execute(call("propose_replace", {
      address: "A1:C2",
      findText: "world",
      replaceText: "earth",
    }));
    expect(res.isError).toBeUndefined();
    const content = res.content as any;
    expect(content).toMatchObject({
      staged: true,
      address: "A1:C2",
      matchCount: 1,
    });
    expect(staged.length).toBe(1);
    const write = staged[0]!;
    expect(write.address).toBe("A1:C2");
    expect(write.values).toEqual([
      [123, "=SUM(A1:B1)", "hello"],
      [456, "earth", 789],
    ]);
    expect(write.before).toEqual([
      [123, "=SUM(A1:B1)", "hello"],
      [456, "world", 789],
    ]);
  });
});
