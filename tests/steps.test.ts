import { describe, expect, it } from "vitest";
import { TOOL_LABELS, stepClass, stepText, toolLabel } from "../src/taskpane/steps.js";

describe("tool step labels", () => {
  it("maps known tool names to human labels", () => {
    expect(toolLabel("read_range", {})).toBe("Reading");
    expect(toolLabel("propose_write", {})).toBe("Preparing a change");
    expect(TOOL_LABELS["get_sheet_context"]).toBe("Inspecting the sheet");
  });

  it("falls back to the raw tool name for unknown tools", () => {
    expect(toolLabel("brand_new_tool", {})).toBe("brand_new_tool");
  });

  it("appends the target address when present", () => {
    expect(toolLabel("read_range", { address: "A1:C10" })).toBe("Reading A1:C10");
    expect(toolLabel("read_range", { address: 42 })).toBe("Reading");
  });
});

describe("tool step status text", () => {
  it("shows an ellipsis while a step is running", () => {
    expect(stepText("Reading A1:C10", "running")).toBe("Reading A1:C10…");
  });

  it("marks failed steps", () => {
    expect(stepText("Reading A1:C10", "error")).toBe("Reading A1:C10 — failed");
  });

  it("leaves completed steps untouched", () => {
    expect(stepText("Reading A1:C10", "done")).toBe("Reading A1:C10");
  });
});

describe("tool step card class", () => {
  it("encodes the status in the card class", () => {
    expect(stepClass("running")).toBe("tool-card running");
    expect(stepClass("done")).toBe("tool-card done");
    expect(stepClass("error")).toBe("tool-card error");
  });
});
