/**
 * Follow-up question suggestions.
 *
 * After an assistant turn the chat should feel like a conversation, not a
 * dead end: deterministic, host-derived questions the user can tap to keep
 * going. Everything here is derived from what tools already returned during
 * the run — no extra sheet reads, no model call, and nothing
 * reconciliation-specific (columns, totals, groups and formulas are general
 * spreadsheet capabilities).
 */

import type { ToolCall, ToolResult } from "../model/tools.js";

export interface FollowUpContext {
  calls: Array<{ call: ToolCall; result: ToolResult }>;
  /** Cap on suggestions returned; defaults to 3. */
  max?: number;
}

/** The payload get_sheet_context returns, as far as suggestions need it. */
interface SheetContextLike {
  sheetName?: string;
  rows?: number;
  columnDetail?: Array<{ letter: string; header: string; inferredType: string }>;
}

const q = (s: string): string => s;

/**
 * Derive up to `max` follow-up questions from the tool traffic of the last
 * run. Deterministic: same results, same questions, in the same order.
 */
export function suggestFollowUps(ctx: FollowUpContext): string[] {
  const max = ctx.max ?? 3;
  const out: string[] = [];
  const seen = new Set<string>();
  const add = (s: string | null | undefined) => {
    if (!s) return;
    const key = s.trim().toLowerCase();
    if (seen.has(key) || out.length >= max) return;
    seen.add(key);
    out.push(s);
  };

  for (const { call, result } of ctx.calls) {
    if (result.isError) continue;
    const content = result.content as Record<string, unknown>;

    if (call.name === "get_sheet_context") {
      const c = content as SheetContextLike;
      const cols = (c.columnDetail ?? []).filter((d) => d.inferredType !== "empty");
      if (cols.length > 0) {
        const first = cols[0]!;
        add(q(`Break down ${first.header} by ${cols[1]?.header ?? "count"}?`));
        const amountCol = cols.find((d) => d.inferredType === "amount" || d.inferredType === "number");
        if (amountCol) add(q(`Total ${amountCol.header} and write it as a live formula?`));
      }
      if (typeof c.rows === "number" && c.rows > 0) {
        add(q(`Sort the data by ${cols[0]?.header ?? "the first column"}?`));
      }
    }

    if (call.name === "aggregate_range") {
      const groups = content.groups as Array<{ key: string; sum: string }> | undefined;
      const top = groups?.[0];
      if (top) add(q(`Show only rows where the group is "${top.key}"?`));
      add(q(`Chart the per-group totals?`));
    }

    if (call.name === "read_range" || call.name === "read_formulas") {
      const addr = typeof content.address === "string" ? content.address : null;
      if (addr && out.length < max) add(q(`Which cells in ${addr} are formulas rather than pasted values?`));
    }
  }

  return out;
}
