# Holy Sheet — a general-purpose AI assistant in Excel

Holy Sheet is a chat-first AI copilot that lives in an Excel task pane and does
whatever a general assistant does in a spreadsheet: reads and explains data,
writes live formulas (`=SUMIF(...)`, not pasted numbers), aggregates group-bys
host-side, sorts and formats ranges, builds charts, and works across multiple
sheets — always through **staged, undo-safe diffs** the user approves.

It is **BYO-key**: every request goes to the user's own OpenRouter account with
the key they paste into settings. No proxy, no vendor, no shared subscription —
your data rides your key.

Built as an **Office JavaScript Add-in** (React + TypeScript), with the entire
core extracted as pure, unit-tested modules that run without Office.

> **Reconciliation is parked.** The repo began as a reconciliation copilot; the
> deterministic recon engine (`src/engine/`, `reconcile_columns`,
> `find_duplicates`) is kept and its tests stay green, but no new recon work is
> done until general capabilities reach parity with Claude-in-Excel.

---

## Current status

- ✅ **General tools** — read/inspect/formulas, `propose_write` (values + live
  formulas), `aggregate_range` group-by, `sort_range`, `propose_format`
  (static + conditional), `propose_chart`, `list_sheets` + sheet-qualified
  ranges, staged table creation — all approval-flow, undo-safe
- ✅ **Agent loop** — OpenRouter tool calling + streaming, schema-validated
  tool calls with bounded repair on malformed calls, opt-in prompt caching and
  cheap-model routing, follow-up suggestions derived host-side
- ✅ **Chat UX** — persistent history, New Chat, tappable follow-ups, diff
  approval cards
- ✅ **Bench harness** — `npm run bench` scores general Excel tasks (accuracy +
  wall time) against the real executor
- ✅ **Tests** — 173/173 vitest, `tsc` clean
- 🔶 **Office sideload packaging** — manifest present; serve over https + icons

## Quick start — run the live demo (no Office needed)

```sh
npm install
npm run build
npx serve dist        # or: python -m http.server 8137 --directory dist
# open http://localhost:8137/taskpane.html
```

The taskpane loads a demo dataset and runs the full chat-assistant loop in a
plain browser: ask it to sum a column with a formula, group by a category,
sort, format negatives red, or chart a range — each proposal arrives as a diff
you Apply or Reject.

## Architecture

```
manifest.xml              Office Add-in manifest (sideload)
src/
  engine/                 parked recon engine (pure TS, tested; kept green)
  model/
    client.ts             BYO-key OpenRouter client: tool calling + streaming
    tools.ts              tool schemas + system prompt handed to the model
  office/
    executor.ts           runs a tool call; host-agnostic, unit-tested
    excelHost.ts          the only code that touches Excel (structural types)
  taskpane/
    agent.ts              the tool-calling loop (validation + repair, caching)
    App.tsx               React UI — streaming, tool cards, diff approval
    markdown.tsx          renders replies as React elements (no innerHTML)
    index.{tsx,css} App.css
  commands/               manifest FunctionFile stub
tests/                    vitest suite (173 tests)
bench/                    general Excel task benchmarks (npm run bench)
scripts/
  build.mjs               esbuild bundle of taskpane + commands entries
```

### How a turn works

The add-in does not guess intent from keywords. The model is given the tools in
`model/tools.ts` and picks; `taskpane/agent.ts` executes what it asked for,
feeds the results back, and repeats until the model answers.

Two invariants hold regardless of what the model says:

- **Heavy arithmetic runs host-side.** Aggregation sums in the executor; the
  model reports returned numbers and never ships thousands of rows through the
  conversation.
- **It cannot write to the sheet directly.** `propose_write` stages a diff.
  Nothing reaches a cell until the user clicks Apply.

## Install & run in Excel

Everything needed is wired up. On this machine the system CA already trusts the
localhost cert and the server runs on `https://localhost:3000`.

```sh
npm run build     # typecheck + icons + bundle dist/
npm run serve     # HTTPS server on https://localhost:3000 with the localhost cert
```

Then sideload the add-in into Excel. The shared-folder catalog is the most
reliable path (works regardless of whether the newer "Apps" store shows an
Upload button in your build):

```sh
# one-time: point Excel at a folder that lists your add-in manifests
scripts/setup-shared-folder.bat   # or run the reg add it performs
mkdir -p manifests && cp manifest.xml manifests/   # folder already has it
```

Then in Excel:
1. **File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs**
2. Under "Categories/Trusted catalogs", check **Catalog URL** that points to the
   `manifests` folder, and enable **"Show in Menu"**
3. Restart Excel → **Home → Add-ins → My Add-ins** → the **Holy Sheet** taskpane
   is listed → click it.

The add-in fetches `https://localhost:3000/taskpane.html` (trusted cert) and
mounts the taskpane on `Office.onReady`.

> The add-in also runs as a standalone web demo in any browser at
> `https://localhost:3000/taskpane.html` (no Office required) — Office.js is
> loaded from the CDN but the dual-mode bootstrap skips `Office.onReady` when
> no host is present.

**First-time cert setup** (already done here, but for a fresh clone):

```sh
npm i -D office-addin-dev-certs
npx office-addin-dev-certs install   # generates + trusts localhost cert
npm run serve                        # reuses ~/.office-addin-dev-certs/
```

> Note: `office-addin-dev-certs` needs to write the CA cert into the system
> trust store (admin elevation on Windows) the first time.

## Models & cost

BYO key, pick a cheap model. Default is `deepseek/deepseek-v3-0724`; prompt
caching and cheap-model routing for tool-result steps are opt-in and can cut
cost further.

## Prior art

Two earlier sketches of the OpenRouter-in-Excel plumbing live in `references/`
(kept as reference, not part of the build):
- `references/OpenRouterExcel.bas` — VBA UDFs, `=OPENROUTER_CHAT(...)` via WinHTTP
- `references/OpenRouterOfficeScript.ts` — Office Script, built-in `fetch`, free Nemotron

## License

MIT
