# Holy Sheet — Dev Roadmap (drives the autonomous dev loop)

**Holy Sheet** (repo `antonibob/holy-sheet`, formerly holy-sheet) is a
general-purpose AI assistant in Excel: chat-first, does whatever Claude in
Excel does — formulas, aggregation, formatting, sorting, charts, multi-sheet
work. Domain-specific reconciliation is PARKED (code stays, no new work) until
general capabilities hit parity; a domain vertical can branch off after that.

Baseline: 87/87 vitest tests passing.

## Rules for the dev loop (non-negotiable)
1. Work on a branch named `auto/<short-topic>` — NEVER commit directly to `main`.
2. All existing tests must pass before opening a PR (`npx vitest run`).
3. Every PR: description states what changed, why, and test/benchmark evidence.
4. One roadmap item per cycle. If blocked, open an issue instead of forcing it.
5. Match existing code style. No rewrites of working modules.
6. General capability first: nothing new that only helps reconciliation.

## Priority order (pick topmost not yet done)
1. **Rename branding** (this cycle): package.json, taskpane title/manifest,
   README — product name is "Holy Sheet".
2. **Formula parity** (issue #1): read cell formulas; extend propose_write to
   emit live `=FORMULA(...)` cells. The sheet must stay recalculable.
3. **Aggregation** (issue #2): group-by/summary computed host-side so the model
   never ships thousands of rows through context.
4. **Chat UX parity**: taskpane feels like a chat assistant — full history,
   streaming steps, follow-up questions about the sheet.
5. **Multi-sheet** (issue #3): list sheets, address ranges across sheets.
6. **Formatting** (issue #4): staged conditional + cell formatting proposals.
7. **Sort/filter** (issue #6): staged sort_range.
8. **Charts** (issue #5): staged chart definitions.
9. **Benchmark harness**: `bench/` with general Excel tasks (not recon
   scenarios), scored on accuracy + wall time; run in every PR.
10. **Error recovery**: agent loop retries malformed tool calls with repair
    prompts instead of failing.
11. **Cost/latency**: prompt caching + smaller-model routing for tool calls.

## Parked (do NOT work on these)
- reconcile_columns, find_duplicates, engine/* reconciliation logic,
  examples/datasets recon scenarios. No new recon tools or tests. Existing
  recon tests stay green — do not delete them.

## Done log
- 2026-12-31 Data-validation (dropdown list) parity increment (general gap beyond
  the 11 items): staged propose_data_validation tool (mode "list" adds an
  in-cell dropdown over a range via the Office.js range.dataValidation channel;
  mode "clear" removes data validation; prior list + allowBlank captured for
  undo; invalid A1 ranges, bad modes, missing/empty/comma-containing/over-long
  items and >50 entries refused; PendingDataValidation approval flow,
  DataValidationCard, step label, system-prompt bullet), 10 new tests
  (tests/data-validation.test.ts), 311/311 tests, typecheck clean (branch
  auto/data-validation).
- 2026-12-30 AutoFilter parity increment (general gap, sort/filter item #7 follow-on):
  staged propose_autofilter tool (apply an AutoFilter to a range or clear the
  worksheet's filter — Office.js worksheet.autoFilter.apply(range)/clear(),
  prior state captured for undo; refusal on invalid A1 ranges, PendingAutoFilter
  approval flow, AutoFilterCard, step label, system-prompt bullet), 8 new
  tests (tests/autofilter.test.ts), 301/301 tests, typecheck clean
  (branch auto/autofilter).
- 2026-12-29 Merge/unmerge parity increment (general gap beyond the 11 items):
  staged propose_merge_range tool (merge/unmerge a range via the Office.js
  merge channel — range.merge(null)/unmerge() with getMergedAreasOrNull for
  undo state; refusal to discard non-empty cells outside the top-left,
  PendingMerge approval flow, MergeRangeCard, step label, system-prompt
  bullet), 7 new tests. Branch auto/merge-cells: nemotron's draft was broken
  (tools.ts syntax error — 12 test files failed to transform; no host merge
  channel, merges were faked through the value channel; zero tests) and was
  rebuilt by the orchestrator. PR #43 verified (293/293 vitest + tsc clean +
  bench 6/6 on branch, again on main post-merge) and merged 2026-12-29.
- 2026-12-28 Cell comments parity increment (general gap beyond the 11 items):
  staged propose_comment tool (add/replace/delete a threaded comment on ONE
  cell via the Office.js comments channel, undo-safe PendingWrite approval
  flow capturing prior comment text, >1-comment cells refused rather than
  clobbered, CommentCard, step label, system-prompt bullet), 12 new tests.
  PR #41 (auto/hyperlink, built last cycle by nemotron + orchestrator) merged
  first this run — 274/274 verified pre-merge. Then PR #42 (branch
  auto/cell-comments) built by nemotron, verified by orchestrator: diff
  reviewed (staged-pattern only, no recon code), 286/286 vitest + tsc clean on
  the branch and again on main after merge. Merged 2026-12-28.
- 2026-12-27 Hyperlink parity increment (general gap beyond the 11 items):
  staged propose_hyperlink tool (set/remove a single cell hyperlink, optional
  display text, previous link captured for undo; Office.js range.hyperlink
  channel, undo-safe PendingWrite approval flow, HyperlinkCard, step label,
  system-prompt bullet), 11 new tests. Branch auto/hyperlink. Built by nemotron
  (session cut off mid-work) and finished by the orchestrator: escaped-quote
  corruption in test file + duplicated tool schema + url/text instead of
  range.hyperlink + missing App.tsx wiring + excelHost Host object lacked
  getFreezePanes/setFreezePanes for the merged freeze tool (runtime capability
  check would always fail) — all fixed. 274/274 vitest + typecheck clean.
- 2026-12-24 Clear contents parity increment (general gap beyond the 11 items):
  staged propose_clear_range tool (contents-only clear — values/formulas
  emptied via the value channel so formatting and notes survive; undo-safe
  PendingWrite approval flow, clearedCount reported, step label, system-prompt
  bullet), 7 new tests. PR #38 (branch auto/clear-range, built by nemotron last
  cycle), verified by orchestrator: diff reviewed (tools schema + executor
  staging + steps label only, no recon code), 254/254 vitest + tsc clean on the
  branch and again on main after merge. Merged 2026-12-24.
- 2026-12-22 Column operations parity increment: staged propose_insert_columns /
  propose_delete_columns (blank columns shift right; all-columns deletion
  refused; pure insertColumnsValues/deleteColumnsValues helpers, undo-safe
  PendingWrite approval flow, step labels, system-prompt bullet), 13 new tests.
  PR #37 (branch auto/column-ops), 247/247 + typecheck clean. Verified and
  merged 2026-12-22. Cheap-model (nemotron) attempt abandoned mid-work with a
  broken test file (row semantics under column names); orchestrator finished
  the implementation. Also merged this cycle: PR #36 staged row operations
  (propose_insert_rows / propose_delete_rows), verified 234/234 before merge.
- 2026-12-19 Find & replace parity increment (all 11 items done, general gap):
  staged propose_replace tool (range find/replace, matchCase/matchEntireCell,
  true substring replacement with literal escaping, matchCount reported,
  undo-safe PendingWrite approval flow), 7 new tests. PR #35
  (branch auto/find-replace), 219/219 + typecheck clean. Verified and merged
  2026-12-20 with one fix from review: dollar-sign sequences in replaceText are
  now escaped via a function replacer so they stay literal (+1 test, 220/220).
- 2026-12-18 Cell notes (general parity beyond the 11-item list): read_notes +
  staged propose_note (single cell, undo-safe apply/revert, approval-flow card),
  14 new tests. PR #34 (branch auto/cell-notes), 212/212. Also merged last
  cycle's PR #33 (chat edit-and-rerun) at the start of this run; all 11 roadmap
  items now complete — markdown rendering and stop-generation were found
  already present (no new increment needed for them).
- 2026-12-17 Chat UX parity, increment 4: edit a past user message and rerun the
  conversation from that point (truncateToUserTurn helper + inline editor in
  App.tsx, blocked while busy). PR #33 (branch auto/chat-edit-rerun), 198/198.
- 2026-12-14 Bench in CI (roadmap #9 completion: "run in every PR"): PR #32 merged — `npm run bench` added to ci.yml test job (offline mock provider, verified no network/API deps); PR #31 (manage_sheets: create/rename/delete sheets, staged rename/delete with approval flow + delete-last-sheet guard) verified 194/194 and merged. Local verification: 194/194 vitest, bench 6/6 accuracy.
- 2026-12-12 Chart data parity (roadmap #8 / issue #5): verified propose_chart fully landed on main — tool schema (column/bar/line/pie + optional title), executor staging case, excelHost applyChart, tests/charts.test.ts; 186/186. Stale chart branches (auto/charts*, rebase-charts) deleted; PR #29 (chat retry) merged, 181/181 verified locally before merge.
- 2026-12-10 Rename branding landed: PR #24 merged (package/README/taskpane/
  strings to "Holy Sheet", HTTP-Referer updated, branding test), 174/174.
- 2026-12-10 Chat UX parity, increment 3: step-status helpers extracted to
  src/taskpane/steps.ts (toolLabel, stepText running-ellipsis/error suffix,
  stepClass) and unit-tested — streaming steps render live with status-aware
  text; 181/181 (branch auto/step-status).
- 2026-12-06 Landed PR #21 (roadmap #10 error recovery: schema-validated tool
  calls with bounded repair prompts, maxRepairs=2) and PR #22 (roadmap #11
  cost/latency: opt-in system-prompt caching + opt-in cheap-model routing for
  tool-result continuation steps). Verified locally 166/166 and 173/173;
  resolved the agent.ts merge conflict between the two branches; 173/173 on
  main after merge.
- 2026-11-26 Formatting parity (roadmap #6 / issue #4): propose_format tool
  stages static (fill/font/bold/italic/numberFormat) and conditional
  (positive/negative/blank/top10) formatting proposals, undo-safe
  apply/revert in excelHost, 130/130 tests (branch auto/formatting, merged
  as PR #15).
- 2026-11-28 Sort/filter parity (roadmap #7 / issue #6): staged sort_range tool
  (header fixed, rows intact, numeric/text compare, blanks last, approval-flow
  diff), 118/118 tests (branch auto/sort-range).
- 2026-11-29 Benchmark harness (roadmap #9, bench/): general Excel scenarios
  (sum/average formulas, group-by aggregation, sort, percent-of-total, derived
  column) run against the real executor via an in-memory grid host and a
  scripted mock provider; scoring recalculates live formulas; `npm run bench`
  prints per-task accuracy + wall time. 122/122 tests (branch auto/bench-harness).
- 2026-12-01 Chat UX parity, increment 2: tappable follow-up questions derived
  host-side from the last run's tool results (suggestFollowUps, general
  capabilities only) (branch auto/followups).
- 2026-11-30 Formula parity (roadmap #2 / issue #1, closed) and aggregation
  parity (roadmap #3 / issue #2, closed) verified present on main: read_formulas
  tool, propose_write live-formula channel via the `formulas` assignment,
  aggregate_range group-by — previously merged without a done-log entry.
- 2026-11-25 Multi-sheet support (roadmap #5 / issue #3): list_sheets tool,
  sheet-qualified ranges in read/formulas/aggregate/propose/create_table,
  105/105 tests (PR #14, branch auto/multi-sheet).
- 2026-11-24 Chat UX parity, increment 1: conversation persists across taskpane
  reloads (localStorage), New Chat control, generic-assistant empty state,
  labels for read_formulas/aggregate_range (branch auto/chat-ux-persistence).
- 2026-11-23 Parity audit vs Claude-in-Excel (PR #7, issues #1–#6).
  Already at parity: undo-safe staged edits, describeColumns-guided picking,
  bounded reads with 5000-row ceiling.
- 2026-11-23 Pivoted to general "Claude-in-Excel" assistant; recon parked.
- 2026-12-10 Rename branding landed (PR #24 merged, 174/174)
- 2026-12-10 Chat UX parity, increment 3: streaming steps landed (PR #26, 174/174)
