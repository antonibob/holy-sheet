/**
 * Benchmark runner: executes every bench task against the real executor with a
 * scripted mock provider standing in for the model, scores the final sheet,
 * and prints per-task accuracy and wall time. Run via `npm run bench`.
 *
 * The point is a repeatable harness for general Excel capability — as real
 * model scripts replace the mock ones, the same scoring applies.
 */
import { createExecutor } from "../src/office/executor.js";
import type { PendingWrite } from "../src/office/executor.js";
import type { ToolCall, ToolResult } from "../src/model/tools.js";
import { makeGridHost } from "./host.js";
import { TASKS } from "./scenarios.js";
import type { BenchTask, ScoringContext, TaskResult } from "./types.js";

export async function runTask(task: BenchTask): Promise<TaskResult> {
  const bench = makeGridHost(task.fixture);
  const execute = createExecutor({
    host: bench.host,
    stageWrite: (write: PendingWrite) => bench.applyWrite(write),
    stageChart: () => {
      // Bench tasks never propose charts; if one does, no-op (nothing to render).
    },
  });

  const started = performance.now();
  const results: ScoringContext["results"] = [];
  let turn = 0;
  while (turn < task.providerScript.length) {
    const calls = task.providerScript[turn]!;
    if (calls.length === 0) break; // an empty turn means the model stopped
    for (const scripted of calls) {
      const call: ToolCall = { id: `t${turn}-${results.length}`, name: scripted.name, args: scripted.args };
      const res = (await execute(call)) as ToolResult;
      results.push({ call: scripted, ok: !res.isError, content: String(res.content) });
    }
    turn++;
  }
  const wallMs = performance.now() - started;

  const ctx: ScoringContext = { grid: bench.grid, writes: bench.writes, results };
  const checks = task.score.flatMap((fn) => fn(ctx));
  return {
    id: task.id,
    instruction: task.instruction,
    passed: checks.every((c) => c.ok),
    wallMs,
    checks,
  };
}

export async function runBenchmarks(tasks: BenchTask[] = TASKS): Promise<TaskResult[]> {
  const out: TaskResult[] = [];
  for (const task of tasks) out.push(await runTask(task));
  return out;
}

// Node-only CLI entry; never fires when the runner is imported from tests.
const proc = (globalThis as { process?: { argv: string[]; exitCode?: number } }).process;

if (proc && /bench\.(mjs|ts)$/.test(proc.argv[1] ?? "")) {
  const results = await runBenchmarks();
  const passed = results.filter((r) => r.passed).length;
  const pad = (s: string, n: number) => (s.length >= n ? s : s + " ".repeat(n - s.length));
  const padl = (s: string, n: number) => (s.length >= n ? s : " ".repeat(n - s.length) + s);
  console.log(pad("task", 28) + padl("status", 9) + padl("ms", 9) + "  checks");
  for (const r of results) {
    const failed = r.checks.filter((c) => !c.ok);
    console.log(
      pad(r.id, 28) +
        padl(r.passed ? "pass" : "FAIL", 9) +
        padl(r.wallMs.toFixed(1), 9) +
        "  " +
        (failed.length === 0
          ? `${r.checks.length}/${r.checks.length}`
          : `${r.checks.length - failed.length}/${r.checks.length} — ` +
            failed.map((f) => `${f.name}${f.detail ? ` (${f.detail})` : ""}`).join("; ")),
    );
  }
  const totalMs = results.reduce((a, r) => a + r.wallMs, 0);
  console.log(`\naccuracy ${passed}/${results.length}  wall ${totalMs.toFixed(1)}ms`);
  proc.exitCode = passed === results.length ? 0 : 1;
}
