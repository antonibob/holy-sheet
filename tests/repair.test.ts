import { describe, it, expect } from "vitest";
import { toolCallProblem } from "../src/taskpane/repair.js";

describe("toolCallProblem", () => {
  it("passes through parseError verbatim", () => {
    expect(toolCallProblem({ id: "c", name: "read_range", args: {}, parseError: "bad json" })).toBe("bad json");
  });

  it("rejects unknown tool names and lists the valid ones", () => {
    const p = toolCallProblem({ id: "c", name: "summarize_everything", args: {} })!;
    expect(p).toContain("Unknown tool");
    expect(p).toContain("read_range");
  });

  it("rejects an empty tool name", () => {
    expect(toolCallProblem({ id: "c", name: "", args: {} })).toMatch(/Unknown tool/);
  });

  it("flags a missing required argument", () => {
    expect(toolCallProblem({ id: "c", name: "read_range", args: {} })).toContain('"address"');
  });

  it("flags a wrong-typed argument", () => {
    expect(toolCallProblem({ id: "c", name: "read_range", args: { address: 42 } })).toMatch(
      /should be a string/,
    );
  });

  it("flags a non-integer where an integer is required", () => {
    expect(toolCallProblem({ id: "c", name: "aggregate_range", args: { address: "A1:C9", groupBy: 0.5, valueColumn: 1 } })).toMatch(
      /should be a integer/,
    );
  });

  it("flags an argument the tool does not accept", () => {
    expect(toolCallProblem({ id: "c", name: "get_sheet_context", args: { address: "A1" } })).toContain(
      'does not accept an argument named "address"',
    );
  });

  it("accepts a fully valid call", () => {
    expect(
      toolCallProblem({ id: "c", name: "read_range", args: { address: "A1:B2", maxRows: 50 } }),
    ).toBeNull();
  });
});
