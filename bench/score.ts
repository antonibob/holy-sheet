/**
 * Reusable scoring helpers for bench scenarios. Each returns CheckResults so
 * the runner can print which specific expectation failed, not just pass/fail.
 */
import { computedGrid, cellAddress } from "./eval.js";
import type { CellValue } from "../src/office/executor.js";
import type { CheckResult, ScoringContext } from "./types.js";

function check(name: string, ok: boolean, detail?: string): CheckResult {
  return { name, ok, detail: ok ? undefined : detail };
}

/** The sheet after recalculation: formulas resolved to numbers. */
export function finalGrid(ctx: ScoringContext): CellValue[][] {
  return computedGrid(ctx.grid);
}

export function cellAt(grid: CellValue[][], address: string): CellValue {
  const m = /^([A-Z]+)(\d+)$/i.exec(address.trim());
  if (!m) return null;
  const col = m[1]!.toUpperCase().split("").reduce((a, ch) => a * 26 + (ch.charCodeAt(0) - 64), 0) - 1;
  return grid[Number(m[2]) - 1]?.[col] ?? null;
}

/** A computed cell must equal an expected number (within 1e-6). */
export function expectCell(address: string, expected: number) {
  return (ctx: ScoringContext): CheckResult[] => {
    const grid = finalGrid(ctx);
    const actual = cellAt(grid, address);
    const ok = typeof actual === "number" && Math.abs(actual - expected) < 1e-6;
    return [
      check(
        `${address} == ${expected}`,
        ok,
        `${address} computed to ${JSON.stringify(actual) ?? "nothing"}, expected ${expected}`,
      ),
    ];
  };
}

/** A cell must hold a live formula containing the given text (case-insensitive). */
export function expectFormula(address: string, fragment: string) {
  return (ctx: ScoringContext): CheckResult[] => {
    const row = Number(/(\d+)$/.exec(address)![1]) - 1;
    const colLetters = /^[A-Z]+/i.exec(address.trim())![0];
    const col = colLetters.toUpperCase().split("").reduce((a, ch) => a * 26 + (ch.charCodeAt(0) - 64), 0) - 1;
    const value = ctx.grid[row]?.[col];
    const ok = typeof value === "string" && value.trim().startsWith("=") && value.toUpperCase().includes(fragment.toUpperCase());
    return [
      check(
        `${address} is a live formula containing ${fragment}`,
        ok,
        `${address} holds ${JSON.stringify(value)}`,
      ),
    ];
  };
}

/** The whole grid must match, row for row (after recalculation). */
export function expectGrid(expected: CellValue[][]) {
  return (ctx: ScoringContext): CheckResult[] => {
    const actual = finalGrid(ctx);
    const same =
      actual.length === expected.length &&
      actual.every((row, r) =>
        expected[r]!.every((v, c) => String(row[c] ?? "") === String(v ?? "")),
      );
    return [
      check(
        "sheet matches expected state",
        same,
        `expected ${JSON.stringify(expected)}, got ${JSON.stringify(actual)}`,
      ),
    ];
  };
}

/** Every tool call in the script must have succeeded. */
export function expectAllToolsOk() {
  return (ctx: ScoringContext): CheckResult[] => {
    const failed = ctx.results.filter((r) => !r.ok);
    return [
      check(
        "all tool calls succeeded",
        failed.length === 0,
        failed.map((f) => `${f.call.name}: ${f.content}`).join("; ") || undefined,
      ),
    ];
  };
}

/** At least one staged write must have landed (the agent proposed something). */
export function expectStagedWrite() {
  return (ctx: ScoringContext): CheckResult[] => [
    check("at least one staged write", ctx.writes.length > 0, "no propose_write was staged"),
  ];
}

export { cellAddress };
