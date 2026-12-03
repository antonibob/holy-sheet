/**
 * Shared shapes for the benchmark harness.
 *
 * The harness runs general Excel tasks — the kind any "Claude in Excel"
 * assistant should handle — against the real executor with a scripted mock
 * provider standing in for the model. Each task ships a sheet fixture, a
 * natural-language-style instruction, a provider script (the tool calls the
 * model would plausibly make) and a scorer that inspects the final sheet.
 */
import type { CellValue, Host, PendingWrite } from "../src/office/executor.js";

/** A tool call the scripted provider emits for one assistant turn. */
export interface ScriptedCall {
  name: string;
  args: Record<string, unknown>;
}

/** One turn of the script; an empty turn ends the loop. */
export type ProviderTurn = ScriptedCall[];

export interface SheetFixture {
  name: string;
  /** Rows including the header row, top-left anchored at A1. */
  rows: CellValue[][];
}

/** What a scorer receives after the task has run. */
export interface ScoringContext {
  /** The fixture grid after staged writes were applied (formulas as strings). */
  grid: CellValue[][];
  /** Every staged write, in order — the "user approved" path. */
  writes: PendingWrite[];
  /** Every tool result the executor produced, in order. */
  results: Array<{ call: ScriptedCall; ok: boolean; content: string }>;
}

export interface CheckResult {
  name: string;
  ok: boolean;
  detail?: string;
}

export interface TaskResult {
  id: string;
  instruction: string;
  passed: boolean;
  wallMs: number;
  checks: CheckResult[];
}

export interface BenchTask {
  id: string;
  /** Natural-language instruction, as a user would type into the taskpane. */
  instruction: string;
  fixture: SheetFixture;
  providerScript: ProviderTurn[];
  score: Array<(ctx: ScoringContext) => CheckResult[]>;
}

/** The Host interface plus a handle on the grid so the runner can stage writes. */
export interface BenchHost {
  host: Host;
  grid: CellValue[][];
  writes: PendingWrite[];
  tables: string[];
  /** Applies a staged write to the grid — the "user clicked Accept" path. */
  applyWrite: (write: PendingWrite) => void;
}
