/**
 * A tiny formula evaluator so scorers can assert on the sheet the way Excel
 * would recalculate it. Deliberately minimal: ranges over SUM/AVERAGE/MIN/MAX/
 * COUNT, plain arithmetic over cell references, and literals. Anything else is
 * left as-is (scorers treat unresolved formulas as failures).
 */
import { anchorOf, columnLetter } from "./host.js";
import type { CellValue } from "../src/office/executor.js";

export type ComputedGrid = CellValue[][];

function num(v: CellValue): number | null {
  if (typeof v === "number") return v;
  if (typeof v === "string" && v.trim() !== "" && !Number.isNaN(Number(v))) return Number(v);
  return null;
}

function evalArgs(grid: ComputedGrid, argList: string, reduce: (values: number[]) => number): number | null {
  const values: number[] = [];
  for (const arg of argList.split(",")) {
    const part = arg.trim();
    const [a, b] = part.split(":");
    const [r0, c0] = anchorOf(a ?? "A1");
    const [r1, c1] = b ? anchorOf(b) : [r0, c0];
    for (let r = r0; r <= r1; r++) {
      for (let c = c0; c <= c1; c++) {
        const n = num(resolveCell(grid, r, c));
        if (n !== null) values.push(n);
      }
    }
  }
  return values.length === 0 ? null : reduce(values);
}

/** Guards against circular references (a formula that includes its own cell). */
const resolving = new Set<string>();

function resolveCell(grid: ComputedGrid, r: number, c: number): CellValue {
  const raw = grid[r]?.[c] ?? null;
  if (typeof raw === "string" && raw.trim().startsWith("=")) {
    const key = `${r},${c}`;
    if (resolving.has(key)) return null; // circular ref: no value, like Excel's #REF
    resolving.add(key);
    try {
      const v = evaluateFormula(grid, raw);
      return v === null ? raw : v;
    } finally {
      resolving.delete(key);
    }
  }
  return raw;
}

const FUNCS: Record<string, (values: number[]) => number> = {
  SUM: (xs) => xs.reduce((a, b) => a + b, 0),
  AVERAGE: (xs) => xs.reduce((a, b) => a + b, 0) / xs.length,
  MIN: (xs) => Math.min(...xs),
  MAX: (xs) => Math.max(...xs),
  COUNT: (xs) => xs.length,
};

/** Evaluate a single `=...` formula against the grid; null when unsupported. */
export function evaluateFormula(grid: ComputedGrid, formula: string): number | null {
  const body = formula.trim().replace(/^=/, "");

  // Substitute every FUNC(args) — ranges or comma-separated refs — with its value.
  let expr = body;
  const fnRe = /([A-Z]+)\(([^()]*)\)/i;
  let m: RegExpExecArray | null;
  while ((m = fnRe.exec(expr))) {
    const fn = FUNCS[m[1]!.toUpperCase()];
    if (!fn || !/^[A-Za-z0-9:$,\s]+$/.test(m[2]!)) return null;
    const v = evalArgs(grid, m[2]!, fn);
    if (v === null) return null;
    expr = expr.slice(0, m.index) + `(${v})` + expr.slice(m.index + m[0].length);
  }

  // Arithmetic over cell refs and literals: =B2*C2  =B2/$B$10  =1+2
  const tokens = expr.replace(/\$/g, "").match(/(\d+\.?\d*)|([A-Z]+[0-9]+)|([()+\-*/])/gi);
  if (!tokens || tokens.join("") !== expr.replace(/\$/g, "").replace(/\s/g, "")) return null;
  const values: (number | string)[] = tokens.map((t) => {
    if (/^[A-Z]+[0-9]+$/i.test(t)) {
      const [r, c] = anchorOf(t);
      return num(resolveCell(grid, r, c)) ?? NaN;
    }
    return Number.isNaN(Number(t)) ? t : Number(t);
  });
  try {
    // Values are trusted numbers/operators only (validated by the token match).
    const expr = values
      .map((v) => (typeof v === "number" ? String(v) : String(v)))
      .join(" ");
    // eslint-disable-next-line no-new-func
    const result = Function(`"use strict"; return (${expr});`)() as unknown;
    return typeof result === "number" && Number.isFinite(result) ? result : null;
  } catch {
    return null;
  }
}

/** The grid as Excel would show it after a recalculation. */
export function computedGrid(grid: CellValue[][]): ComputedGrid {
  return grid.map((row, r) => row.map((_, c) => resolveCell(grid, r, c)));
}

/** Rebuild an A1 address from zero-based indices. */
export function cellAddress(r: number, c: number): string {
  return `${columnLetter(c)}${r + 1}`;
}
