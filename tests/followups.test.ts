import { describe, expect, it } from "vitest";
import { suggestFollowUps } from "../src/taskpane/followups.js";
import type { ToolCall, ToolResult } from "../src/model/tools.js";

const call = (name: string, args: Record<string, unknown> = {}): ToolCall => ({
  id: `c-${name}`,
  name,
  args,
});

const ok = (call: ToolCall, content: unknown): { call: ToolCall; result: ToolResult } => ({
  call,
  result: { toolCallId: call.id, name: call.name, content },
});

describe("suggestFollowUps", () => {
  it("returns questions derived from sheet context", () => {
    const runs = [
      ok(call("get_sheet_context"), {
        sheetName: "Sheet1",
        rows: 42,
        columnDetail: [
          { letter: "A", header: "Region", inferredType: "text" },
          { letter: "B", header: "Amount", inferredType: "amount" },
        ],
      }),
    ];
    const qs = suggestFollowUps({ calls: runs });
    expect(qs.length).toBeGreaterThan(0);
    expect(qs.length).toBeLessThanOrEqual(3);
    expect(qs.some((x) => x.includes("Amount"))).toBe(true);
  });

  it("suggests nothing when no tools ran", () => {
    expect(suggestFollowUps({ calls: [] })).toEqual([]);
  });

  it("skips failed tool calls", () => {
    const c = call("get_sheet_context");
    expect(
      suggestFollowUps({
        calls: [{ call: c, result: { toolCallId: c.id, name: c.name, content: { error: "x" }, isError: true } }],
      }),
    ).toEqual([]);
  });

  it("suggests a drill-down from aggregate_range top group", () => {
    const qs = suggestFollowUps({
      calls: [
        ok(call("aggregate_range", { address: "A1:B9", groupBy: 0, valueColumn: 1 }), {
          groups: [{ key: "West", count: 4, sum: "120.00" }],
          totalGroups: 1,
          grandSum: "120.00",
        }),
      ],
    });
    expect(qs.some((x) => x.includes("West"))).toBe(true);
  });

  it("respects the max cap and dedupes", () => {
    const ctxCall = call("get_sheet_context");
    const detail = [
      { letter: "A", header: "Region", inferredType: "text" },
      { letter: "B", header: "Amount", inferredType: "amount" },
    ];
    const qs = suggestFollowUps({
      calls: [
        ok(ctxCall, { rows: 10, columnDetail: detail }),
        ok(call("get_sheet_context"), { rows: 10, columnDetail: detail }),
      ],
      max: 2,
    });
    expect(qs.length).toBeLessThanOrEqual(2);
    expect(new Set(qs.map((x) => x.toLowerCase())).size).toBe(qs.length);
  });
});
