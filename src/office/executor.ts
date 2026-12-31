/**
 * Tool execution.
 *
 * The model chooses a tool; this runs it. Everything host-specific sits behind
 * the Host interface so the dispatch logic below is unit-testable without an
 * Excel instance — CI has no Office host.
 *
 * One rule is enforced here rather than trusted to the prompt: nothing in this
 * file writes to the worksheet. propose_write stages a diff for the user to
 * accept. If the model hallucinates that it saved something, the sheet is still
 * untouched.
 */

import { findDuplicates, parseAmount } from "../engine/index.js";
import { reconcileTwoColumns } from "../taskpane/reconcile.js";
import type { ToolCall, ToolResult } from "../model/tools.js";

export type CellValue = string | number | boolean | null;

export interface ColumnInfo {
  /** Spreadsheet letter for this column, e.g. "C". */
  letter: string;
  /** Zero-based offset within the range that was inspected. */
  index: number;
  header: string;
  inferredType: "amount" | "date" | "text" | "number" | "empty";
  sample: string[];
}

export interface RawSheetContext {
  sheetName: string;
  /** Null when the sheet is empty. */
  usedRangeAddress: string | null;
  rowCount: number;
  columnCount: number;
  selectionAddress: string | null;
  /** Header + a bounded sample of data rows from the used range. */
  sample: CellValue[][];
  /** Formula view of the same rows, when the host can provide it. */
  sampleFormulas?: string[][];
  tables: Array<{ name: string; address: string }>;
}

export interface ReadResult {
  address: string;
  values: CellValue[][];
  truncated: boolean;
  totalRows: number;
}

export interface FormulaReadResult {
  address: string;
  /**
   * The formula view of each cell: "=SUM(A1:A9)" for live formulas, the plain
   * literal for constant cells. This is what distinguishes a computed cell
   * from a pasted number.
   */
  formulas: string[][];
  truncated: boolean;
  totalRows: number;
}

/** Everything the executor needs from the spreadsheet host. */
export interface Host {
  getSheetContext(sampleRows: number): Promise<RawSheetContext>;
  getSheetNames(): Promise<string[]>;
  readRange(address: string, maxRows: number): Promise<ReadResult>;
  readFormulas(address: string, maxRows: number): Promise<FormulaReadResult>;
  /** Reads cell notes over a range. Optional: hosts without note support fail gracefully. */
  readNotes?(address: string): Promise<NotesReadResult>;
  createTable(address: string, hasHeaders: boolean): Promise<{ address: string }>;
  addWorksheet?(name: string): Promise<void>;
  renameWorksheet?(oldName: string, newName: string): Promise<void>;
  deleteWorksheet?(name: string): Promise<void>;
  /** Reads the active view's freeze state. Optional: hosts without pane support fail gracefully. */
  getFreezePanes?(): Promise<FreezeState>;
  /** Applies a freeze state (0/0 unfreezes). Optional: hosts without pane support fail gracefully. */
  setFreezePanes?(frozenRows: number, frozenColumns: number): Promise<void>;
  /** Reads the hyperlink of a cell. Optional: hosts without hyperlink support fail gracefully. */
  getHyperlink?(address: string): Promise<HyperlinkState | null>;
  /** Applies a hyperlink state (url/text or null to remove). Optional: hosts without hyperlink support fail gracefully. */
  applyHyperlink?(pending: PendingHyperlink): Promise<AppliedHyperlink>;
  /** Revert an applied hyperlink. */
  revertHyperlink?(applied: AppliedHyperlink): Promise<void>;
  /** Reads the threaded comment on a cell. Optional: hosts without comment support fail gracefully. */
  getComment?(address: string): Promise<CommentState | null>;
  /** Applies a comment state (text or null to delete). Optional: hosts without comment support fail gracefully. */
  applyComment?(pending: PendingComment): Promise<AppliedComment>;
  /** Revert an applied comment. */
  revertComment?(applied: AppliedComment): Promise<void>;
  /** Reads whether a range is currently merged. Optional: hosts without merge support fail gracefully. */
  getMergeState?(address: string): Promise<MergeState>;
  /** Applies a merge/unmerge. Optional: hosts without merge support fail gracefully. */
  applyMerge?(pending: PendingMerge): Promise<AppliedMerge>;
  /** Revert an applied merge/unmerge. */
  revertMerge?(applied: AppliedMerge): Promise<void>;
  /** Reads whether the worksheet has an AutoFilter. Optional: hosts without AutoFilter support fail gracefully. */
  getAutoFilterState?(address: string): Promise<AutoFilterState>;
  /** Applies or clears an AutoFilter. Optional: hosts without AutoFilter support fail gracefully. */
  applyAutoFilter?(pending: PendingAutoFilter): Promise<AppliedAutoFilter>;
  /** Revert an applied AutoFilter change. */
  revertAutoFilter?(applied: AppliedAutoFilter): Promise<void>;
  /** Reads a range's current data validation. Optional: hosts without support fail gracefully. */
  getDataValidationState?(address: string): Promise<DataValidationState>;
  /** Applies or clears data validation. Optional: hosts without support fail gracefully. */
  applyDataValidation?(pending: PendingDataValidation): Promise<AppliedDataValidation>;
  /** Revert an applied data validation change. */
  revertDataValidation?(applied: AppliedDataValidation): Promise<void>;
}

/** A change awaiting the user's yes/no. Never applied by the executor. */
export interface PendingWrite {
  id: string;
  address: string;
  note: string;
  values: CellValue[][];
  /** Current cell contents, so the UI can show a before/after diff. */
  before: CellValue[][];
}

/**
 * Static formatting to apply to a range: fill, font and number format.
 * Only the properties actually present are touched — absent means "leave
 * as-is", never "reset to default".
 */
export interface FormatSpec {
  /** Cell background as #RGB or #RRGGBB hex. */
  fill?: string;
  /** Font colour as #RGB or #RRGGBB hex. */
  fontColor?: string;
  bold?: boolean;
  italic?: boolean;
  /** Excel number format code, e.g. "#,##0.00" or "0.0%". */
  numberFormat?: string;
}

/**
 * A rule-driven conditional format over a range. The condition is evaluated by
 * Excel itself, so the formatting tracks the data as it changes.
 */
export interface ConditionalSpec {
  /** Which cells the rule matches. */
  when: "positive" | "negative" | "blank" | "top10";
  /** Style applied to matching cells. */
  style: FormatSpec;
}

const HEX_COLOR = /^#(?:[0-9a-f]{3}|[0-9a-f]{6})$/i;

export function isValidHexColor(v: unknown): v is string {
  return typeof v === "string" && HEX_COLOR.test(v.trim());
}

/** Anything wrong with a proposed format; null when it is usable. */
export function formatProblems(format: FormatSpec, conditional?: ConditionalSpec): string[] {
  const problems: string[] = [];
  for (const key of ["fill", "fontColor"] as const) {
    const v = format[key];
    if (v !== undefined && !isValidHexColor(v)) {
      problems.push(`\`${key}\` must be a hex colour like "#RRGGBB", got "${v}".`);
    }
  }
  if (format.numberFormat !== undefined && format.numberFormat.trim() === "") {
    problems.push("`numberFormat` must be a non-empty Excel format code.");
  }
  if (
    !format.fill &&
    !format.fontColor &&
    format.bold === undefined &&
    format.italic === undefined &&
    format.numberFormat === undefined
  ) {
    problems.push("Set at least one of fill, fontColor, bold, italic or numberFormat.");
  }
  if (conditional) {
    if (!["positive", "negative", "blank", "top10"].includes(conditional.when)) {
      problems.push(`\`conditional.when\` must be one of positive, negative, blank, top10.`);
    }
    if (!isValidHexColor(conditional.style.fill) && !isValidHexColor(conditional.style.fontColor)) {
      problems.push("A conditional rule needs a `fill` or `fontColor` to be visible.");
    }
  }
  return problems;
}

/** A formatting change awaiting the user's yes/no, mirroring PendingWrite. */
export interface PendingFormat {
  id: string;
  address: string;
  note: string;
  format: FormatSpec;
  conditional?: ConditionalSpec;
}

/** A chart awaiting the user's yes/no. Never applied by the executor. */
export type ChartKind = "column" | "bar" | "line" | "pie";

/** A chart awaiting the user's yes/no. Never applied by the executor. */
export interface PendingChart {
  id: string;
  address: string;
  chartType: ChartKind;
  title?: string;
}

/** Freeze/unfreeze state of a worksheet's pane view. */
export interface FreezeState {
  frozen: boolean;
  frozenRows: number;
  frozenColumns: number;
}

/** A staged freeze/unfreeze-panes proposal awaiting the user's yes/no. */
export interface PendingFreezePanes {
  id: string;
  /** Cell the panes freeze at ("B2" freezes row 1 and column A); kept for display. */
  address: string;
  note: string;
  /** The view's freeze state before the change (for undo). */
  previousState: FreezeState;
  /** The freeze state after the change. */
  newState: FreezeState;
}

export interface PendingSheetRename {
  id: string;
  oldName: string;
  newName: string;
  note: string;
}

export interface PendingSheetDelete {
  id: string;
  name: string;
  note: string;
}

/** A note read off one cell: its plain text and where it sits. */
export interface CellNote {
  /** Cell address qualified with the sheet it was read from. */
  cell: string;
  /** The note's plain text. */
  text: string;
}

export interface NotesReadResult {
  address: string;
  notes: CellNote[];
}

/** A cell note awaiting the user's yes/no. Never applied by the executor. */
export interface PendingNote {
  id: string;
  address: string;
  /** The note text to put on the cell. */
  text: string;
}

/**
 * Apply a pending note to a simple in-memory store (cell address -> text).
 * Pure and host-free, so the staged-approval flow is unit-testable; the Excel
 * host runs the same capture-then-overwrite against Office.js.
 */
export function applyNoteToStore(pending: PendingNote, store: Map<string, string>): { address: string; prior: string | null } {
  const prior = store.get(pending.address) ?? null;
  store.set(pending.address, pending.text);
  return { address: pending.address, prior };
}

/** Put a note back the way it was; a note that did not exist before is removed. */
export function revertNoteInStore(applied: { address: string; prior: string | null }, store: Map<string, string>): void {
  if (applied.prior === null) store.delete(applied.address);
  else store.set(applied.address, applied.prior);
}

/** The state of a cell's hyperlink: URL and display text. */
export interface HyperlinkState {
  /** The URL string, or null when no hyperlink. */
  url: string | null;
  /** The display text, or null when the URL is shown as-is. */
  text: string | null;
}

/** A cell hyperlink awaiting the user's yes/no. Never applied by the executor. */
export interface PendingHyperlink {
  id: string;
  address: string;
  /** One short line telling the user what this change does, shown above the proposal. */
  note: string;
  /** The hyperlink state before the change (for undo). */
  previousState: HyperlinkState;
  /** The hyperlink state after the change. */
  newState: HyperlinkState;
}

/** Everything needed to put a cell hyperlink back. */
export interface AppliedHyperlink {
  address: string;
  /** The hyperlink state before we changed it. */
  previousState: HyperlinkState;
}

/** The state of a cell's threaded comment: its plain text (null when none). */
export interface CommentState {
  /** The comment's plain text, or null when the cell has none. */
  text: string | null;
}

/** A cell comment awaiting the user's yes/no. Never applied by the executor. */
export interface PendingComment {
  id: string;
  address: string;
  /** One short line telling the user what this change does, shown above the proposal. */
  note: string;
  /** The comment state before the change (for undo). */
  previousState: CommentState;
  /** The comment state after the change. */
  newState: CommentState;
}

/** Everything needed to put a cell comment back. */
export interface AppliedComment {
  address: string;
  /** The comment state before we changed it. */
  previousState: CommentState;
}

/** The merge state of a range: whether it is currently a single merged area. */
export interface MergeState {
  /** True when the whole range sits inside one merged area. */
  merged: boolean;
}

/** A merge/unmerge proposal awaiting the user's yes/no. Never applied by the executor. */
export interface PendingMerge {
  id: string;
  address: string;
  /** One short line telling the user what this change does, shown above the proposal. */
  note: string;
  mode: "merge" | "unmerge";
  /** The merge state before the change (for undo). */
  previousState: MergeState;
}

/** Everything needed to put a range's merge state back. */
export interface AppliedMerge {
  address: string;
  /** The merge state before we changed it. */
  previousState: MergeState;
}

/** The AutoFilter state of a worksheet: whether a filter is currently on. */
export interface AutoFilterState {
  /** True when the worksheet's AutoFilter has filter criteria set. */
  applied: boolean;
}

/** An AutoFilter apply/clear proposal awaiting the user's yes/no. Never applied by the executor. */
export interface PendingAutoFilter {
  id: string;
  address: string;
  /** One short line telling the user what this change does, shown above the proposal. */
  note: string;
  mode: "apply" | "clear";
  /** The AutoFilter state before the change (for undo). */
  previousState: AutoFilterState;
}

/** Everything needed to put a worksheet's AutoFilter back. */
export interface AppliedAutoFilter {
  address: string;
  /** The AutoFilter state before we changed it. */
  previousState: AutoFilterState;
}

/** A range's data-validation state (for undo). */
export interface DataValidationState {
  /** True when the range already carries a dropdown (list) validation. */
  hasList: boolean;
  /** Existing dropdown choices (empty when hasList is false). */
  items: string[];
  /** Whether blanks are currently allowed. */
  allowBlank: boolean;
}

/** A data-validation list/clear proposal awaiting the user's yes/no. Never applied by the executor. */
export interface PendingDataValidation {
  id: string;
  address: string;
  /** One short line telling the user what this change does, shown above the proposal. */
  note: string;
  mode: "list" | "clear";
  /** Dropdown choices (empty for clear). */
  items: string[];
  allowBlank: boolean;
  /** The data validation state before the change (for undo). */
  previousState: DataValidationState;
}

/** Everything needed to put a range's data validation back. */
export interface AppliedDataValidation {
  address: string;
  /** The data validation state before we changed it. */
  previousState: DataValidationState;
}

export interface ExecutorDeps {
  host: Host;
  /** Shows the user a diff; returns what the model is told. */
  stageWrite: (write: PendingWrite) => void;
  /** Shows the user a formatting preview; the sheet is untouched until accepted. */
  stageFormat?: (format: PendingFormat) => void;
  /** Shows the user a chart proposal. */
  stageChart: (chart: PendingChart) => void;
  /** Shows the user a sheet rename proposal. */
  stageSheetRename?: (rename: PendingSheetRename) => void;
  /** Shows the user a sheet delete proposal. */
  stageSheetDelete?: (del: PendingSheetDelete) => void;
  /** Shows the user a cell-note proposal. */
  stageNote?: (note: PendingNote) => void;
  /** Shows the user a freeze/unfreeze-panes proposal. */
  stageFreezePanes?: (freeze: PendingFreezePanes) => void;
  stageHyperlink?: (hyperlink: PendingHyperlink) => void;
  /** Shows the user a cell-comment proposal. */
  stageComment?: (comment: PendingComment) => void;
  /** Shows the user a merge/unmerge proposal. */
  stageMerge?: (merge: PendingMerge) => void;
  /** Shows the user an AutoFilter apply/clear proposal. */
  stageAutoFilter?: (autofilter: PendingAutoFilter) => void;
  /** Shows the user a data-validation list/clear proposal. */
  stageDataValidation?: (validation: PendingDataValidation) => void;
}

const DEFAULT_SAMPLE_ROWS = 8;
const DEFAULT_MAX_ROWS = 200;
/** Hard ceiling regardless of what the model asks for; keeps the bridge sane. */
const ABSOLUTE_MAX_ROWS = 5000;

/** Zero-based column index to spreadsheet letter: 0 -> A, 26 -> AA. */
export function columnLetter(index: number): string {
  let n = index;
  let out = "";
  do {
    out = String.fromCharCode(65 + (n % 26)) + out;
    n = Math.floor(n / 26) - 1;
  } while (n >= 0);
  return out;
}

/** Leading column index of an A1 address, so range offsets map to real letters. */
export function startColumnOf(address: string): number {
  const cell = address.includes("!") ? address.slice(address.indexOf("!") + 1) : address;
  const m = /^\$?([A-Z]+)/i.exec(cell.trim());
  if (!m?.[1]) return 0;
  return m[1]
    .toUpperCase()
    .split("")
    .reduce((acc, ch) => acc * 26 + (ch.charCodeAt(0) - 64), 0) - 1;
}

/** Leading row index (zero-based) of an A1 address. */
export function startRowOf(address: string): number {
  const cell = address.includes("!") ? address.slice(address.indexOf("!") + 1) : address;
  const m = /^\$?[A-Z]+\$?(\d+)/i.exec(cell.trim());
  return m?.[1] ? Number(m[1]) - 1 : 0;
}

function looksLikeDate(s: string): boolean {
  if (!/\d/.test(s)) return false;
  return /^\d{4}-\d{2}-\d{2}/.test(s) || /^\d{1,2}[/-]\d{1,2}[/-]\d{2,4}$/.test(s);
}

function looksLikeAmount(s: string): boolean {
  // Accounting shapes: 1,234.56  (123.45)  $45.00  45.00 CR
  return /^[($\s]*-?[\d,]+(\.\d{1,2})?[)\s]*(DR|CR)?$/i.test(s.trim()) && /\d/.test(s);
}

function inferType(samples: string[]): ColumnInfo["inferredType"] {
  const nonEmpty = samples.filter((s) => s.trim() !== "");
  if (nonEmpty.length === 0) return "empty";
  const ratio = (pred: (s: string) => boolean) =>
    nonEmpty.filter(pred).length / nonEmpty.length;
  if (ratio(looksLikeDate) > 0.6) return "date";
  if (ratio(looksLikeAmount) > 0.6) return "amount";
  if (ratio((s) => !Number.isNaN(Number(s))) > 0.6) return "number";
  return "text";
}

/**
 * Describe the columns of a sampled range so the model can pick indices without
 * guessing. This is what makes hardcoding "columns 0 and 1" unnecessary.
 */
export function describeColumns(sample: CellValue[][], baseAddress: string | null): ColumnInfo[] {
  if (sample.length === 0) return [];
  const startCol = baseAddress ? startColumnOf(baseAddress) : 0;
  const width = Math.max(...sample.map((r) => r.length));
  const headerRow = sample[0] ?? [];
  const body = sample.slice(1);
  return Array.from({ length: width }, (_, i) => {
    const samples = body.map((r) => String(r[i] ?? ""));
    return {
      letter: columnLetter(startCol + i),
      index: i,
      header: String(headerRow[i] ?? "").trim() || `(column ${columnLetter(startCol + i)})`,
      inferredType: inferType(samples),
      sample: samples.slice(0, 3),
    };
  });
}

/**
 * Sort a range's rows by one column, keeping the first row (header) fixed and
 * every row intact. Pure: returns new arrays, never mutates the input.
 * Numeric-looking cells compare as numbers, everything else as text; blank
 * cells sink to the bottom regardless of direction.
 */
export function sortRangeValues(
  values: CellValue[][],
  column: number,
  direction: "asc" | "desc",
): CellValue[][] {
  const header = values[0] ?? [];
  const body = values.slice(1).map((row) => [...row]);
  const isEmpty = (v: CellValue) => v === null || v === undefined || String(v).trim() === "";
  const numeric = (v: CellValue): number | null => {
    if (typeof v === "number") return v;
    const s = String(v).trim();
    if (s === "" || Number.isNaN(Number(s))) return null;
    return Number(s);
  };
  const dir = direction === "desc" ? -1 : 1;
  body.sort((ra, rb) => {
    const a = ra[column] ?? null;
    const b = rb[column] ?? null;
    const ae = isEmpty(a);
    const be = isEmpty(b);
    if (ae && be) return 0;
    if (ae) return 1; // blanks last, whichever way we sort
    if (be) return -1;
    const an = numeric(a);
    const bn = numeric(b);
    if (an !== null && bn !== null) return (an - bn) * dir;
    return String(a).localeCompare(String(b)) * dir;
  });
  return [header, ...body];
}

/**
 * Insert `count` blank rows at zero-based offset `atRow`, shifting the rows
 * below down. Pure: returns new arrays, never mutates the input. Row width is
 * preserved from the widest existing row so the diff stays a clean grid.
 */
export function insertRowsValues(
  values: CellValue[][],
  atRow: number,
  count: number,
): CellValue[][] {
  const width = Math.max(0, ...values.map((r) => r.length));
  const blank = Array.from({ length: count }, () => Array.from({ length: width }, () => null));
  const out = values.map((r) => [...r]);
  out.splice(atRow, 0, ...blank);
  return out;
}

/**
 * Insert `count` blank columns at zero-based offset `atColumn`, shifting the
 * columns to the right. Pure: returns new arrays, never mutates the input.
 * Rows may be ragged; a short row is padded up to the widest row so the diff
 * stays a clean grid.
 */
export function insertColumnsValues(
  values: CellValue[][],
  atColumn: number,
  count: number,
): CellValue[][] {
  const width = Math.max(0, ...values.map((r) => r.length));
  return values.map((r) => {
    const row: CellValue[] = [...r, ...Array.from({ length: width - r.length }, () => null)];
    row.splice(atColumn, 0, ...Array.from({ length: count }, () => null));
    return row;
  });
}

/**
 * Remove columns `fromColumn`..`toColumn` (both zero-based, inclusive) from
 * every row. Pure: returns new arrays, never mutates the input.
 */
export function deleteColumnsValues(
  values: CellValue[][],
  fromColumn: number,
  toColumn: number,
): CellValue[][] {
  return values.map(
    (r) => [...r.slice(0, fromColumn), ...r.slice(toColumn + 1)],
  );
}

/**
 * Remove rows `fromRow`..`toRow` (both zero-based, inclusive). Pure: returns
 * new arrays, never mutates the input.
 */
export function deleteRowsValues(
  values: CellValue[][],
  fromRow: number,
  toRow: number,
): CellValue[][] {
  return [...values.slice(0, fromRow), ...values.slice(toRow + 1)];
}

function ok(call: ToolCall, content: unknown): ToolResult {
  return { toolCallId: call.id, name: call.name, content };
}

function fail(call: ToolCall, message: string): ToolResult {
  return { toolCallId: call.id, name: call.name, content: { error: message }, isError: true };
}

/** Read a required argument, reporting clearly instead of coercing nonsense. */
function str(args: Record<string, unknown>, key: string): string | null {
  const v = args[key];
  return typeof v === "string" && v.trim() !== "" ? v.trim() : null;
}

function int(args: Record<string, unknown>, key: string): number | null {
  const v = args[key];
  if (typeof v === "number" && Number.isInteger(v)) return v;
  // Models routinely send "2" where the schema says integer.
  if (typeof v === "string" && /^-?\d+$/.test(v.trim())) return Number(v.trim());
  return null;
}

/** One group in an aggregate_range result. Money is exact integer cents. */
export interface AggregateGroup {
  key: string;
  count: number;
  sumCents: number;
  minCents: number | null;
  maxCents: number | null;
  /** Row offsets (within the read range) of members, for click-through. */
  rows: number[];
  /** Members whose amount actually parsed — the denominator for avg. */
  parsedCount: number;
}

export interface AggregateOptions {
  aggregations?: string[];
  maxGroups?: number;
}

export interface AggregateResult {
  groups: AggregateGroup[];
  totalGroups: number;
  grandSumCents: number;
  rowCount: number;
  /** Non-empty cells in valueColumn that could not be read as amounts. */
  parseFailures: Array<{ row: number; raw: string }>;
}

/**
 * Host-side group-by/summary over one text/group column and one amount column.
 *
 * Exists so the model never has to pull thousands of rows into context to add
 * them up. All money arithmetic is exact integer cents via the shared amount
 * parser (parentheses negatives, DR/CR, currency symbols), and rows whose
 * amount cannot be parsed are reported back rather than dropped silently.
 */
export function aggregateRange(
  values: CellValue[][],
  groupBy: number,
  valueColumn: number,
  opts: AggregateOptions = {},
): AggregateResult {
  const body = values.slice(1); // first row is the header, matching read_range/reconcile conventions
  const groups = new Map<string, AggregateGroup>();
  const parseFailures: Array<{ row: number; raw: string }> = [];
  let grandSumCents = 0;

  body.forEach((row, offset) => {
    const raw = row[valueColumn];
    const key = String(row[groupBy] ?? "").trim() || "(blank)";
    let g = groups.get(key);
    if (!g) {
      g = { key, count: 0, sumCents: 0, minCents: null, maxCents: null, rows: [], parsedCount: 0 };
      groups.set(key, g);
    }
    g.count += 1;
    g.rows.push(offset);

    if (raw === null || raw === undefined || String(raw).trim() === "") return; // absence, not an error
    const parsed = parseAmount(raw as string | number);
    if (!parsed.ok) {
      parseFailures.push({ row: offset + 2, raw: String(raw) }); // +2: skip header, 1-based
      return;
    }
    g.minCents = g.minCents === null ? parsed.cents : Math.min(g.minCents, parsed.cents);
    g.maxCents = g.maxCents === null ? parsed.cents : Math.max(g.maxCents, parsed.cents);
    g.sumCents += parsed.cents;
    g.parsedCount += 1;
    grandSumCents += parsed.cents;
  });

  const maxGroups = opts.maxGroups ?? 200;
  const sorted = [...groups.values()].sort((a, b) => b.sumCents - a.sumCents || a.key.localeCompare(b.key));
  return {
    groups: sorted.slice(0, maxGroups),
    totalGroups: groups.size,
    grandSumCents,
    rowCount: body.length,
    parseFailures,
  };
}

let writeSeq = 0;

export function createExecutor(deps: ExecutorDeps) {
  const { host, stageWrite, stageFormat, stageChart, stageSheetRename, stageSheetDelete, stageNote, stageFreezePanes, stageHyperlink, stageComment, stageMerge, stageAutoFilter, stageDataValidation } = deps;

  return async function execute(call: ToolCall): Promise<ToolResult> {
    switch (call.name) {
      case "get_sheet_context": {
        const ctx = await host.getSheetContext(DEFAULT_SAMPLE_ROWS);
        return ok(call, {
          sheetName: ctx.sheetName,
          usedRange: ctx.usedRangeAddress,
          rows: ctx.rowCount,
          columns: ctx.columnCount,
          selection: ctx.selectionAddress,
          tables: ctx.tables,
          columnDetail: describeColumns(ctx.sample, ctx.usedRangeAddress),
          sampleRows: ctx.sample,
          sampleFormulas: ctx.sampleFormulas,
          note:
            ctx.rowCount === 0
              ? "The sheet is empty."
              : "Column indices in columnDetail are offsets within usedRange, which is what the reconcile and duplicate tools expect.",
        });
      }
      case "list_sheets": {
        const names = await host.getSheetNames();
        return ok(call, { names });
      }

      case "read_range": {
        const address = str(call.args, "address");
        if (!address) return fail(call, "read_range needs an `address`, e.g. \"A1:D200\".");
        const requested = int(call.args, "maxRows") ?? DEFAULT_MAX_ROWS;
        const maxRows = Math.min(Math.max(requested, 1), ABSOLUTE_MAX_ROWS);
        const res = await host.readRange(address, maxRows);
        return ok(call, {
          address: res.address,
          values: res.values,
          totalRows: res.totalRows,
          truncated: res.truncated,
          note: res.truncated
            ? `Showing the first ${res.values.length} of ${res.totalRows} rows. Totals must come from a tool, not from counting these.`
            : undefined,
        });
      }

      case "read_formulas": {
        const address = str(call.args, "address");
        if (!address) return fail(call, "read_formulas needs an `address`, e.g. \"A1:D200\".");
        const requested = int(call.args, "maxRows") ?? DEFAULT_MAX_ROWS;
        const maxRows = Math.min(Math.max(requested, 1), ABSOLUTE_MAX_ROWS);
        const res = await host.readFormulas(address, maxRows);
        return ok(call, {
          address: res.address,
          formulas: res.formulas,
          totalRows: res.totalRows,
          truncated: res.truncated,
          note: res.truncated
            ? `Showing the formula view of the first ${res.formulas.length} of ${res.totalRows} rows.`
            : "Cells shown as literals are constants; cells shown with a leading = are live formulas the sheet recalculates.",
        });
      }

      case "read_notes": {
        const address = str(call.args, "address");
        if (!address) return fail(call, "read_notes needs an `address`, e.g. \"A1:C99\".");
        if (!host.readNotes) return fail(call, "This host does not support reading cell notes.");
        const res = await host.readNotes(address);
        return ok(call, {
          address: res.address,
          count: res.notes.length,
          notes: res.notes,
          note:
            res.notes.length === 0
              ? "No cell notes in that range — an empty result is normal, not an error."
              : undefined,
        });
      }

      case "propose_note": {
        const address = str(call.args, "address");
        const text = str(call.args, "text");
        if (!address) return fail(call, "propose_note needs a single-cell `address`, e.g. \"B2\" or \"Sheet2!B2\".");
        if (!text) return fail(call, "propose_note needs the note `text` to put on the cell.");
        const bare = address.includes("!") ? address.slice(address.indexOf("!") + 1) : address;
        if (bare.includes(":")) {
          return fail(call, "propose_note works on ONE cell only; drop the range and name the cell, e.g. \"B2\".");
        }
        const cellNote: PendingNote = { id: `n${++writeSeq}`, address, text };
        stageNote?.(cellNote);
        return ok(call, {
          staged: true,
          address,
          message:
            "Shown to the user as a note proposal awaiting their approval. The cell note is unchanged until they accept. Say you have proposed the note — do not claim it has been added.",
        });
      }

      case "reconcile_columns": {
        const address = str(call.args, "address");
        const colA = int(call.args, "columnA");
        const colB = int(call.args, "columnB");
        if (!address) return fail(call, "reconcile_columns needs an `address`.");
        if (colA === null || colB === null) {
          return fail(call, "reconcile_columns needs integer `columnA` and `columnB` offsets within the address.");
        }
        if (colA === colB) return fail(call, "columnA and columnB are the same column.");
        const res = await host.readRange(address, ABSOLUTE_MAX_ROWS);
        if (res.truncated) {
          return fail(
            call,
            `That range has ${res.totalRows} rows, beyond the ${ABSOLUTE_MAX_ROWS}-row limit for a single reconciliation. Narrow the address.`,
          );
        }
        const width = Math.max(0, ...res.values.map((r) => r.length));
        if (colA >= width || colB >= width) {
          return fail(call, `The range is ${width} column(s) wide; columnA=${colA} columnB=${colB} is out of bounds.`);
        }
        const summary = reconcileTwoColumns(
          res.values as Array<Array<string | number | null | undefined>>,
          colA,
          colB,
          { toleranceCents: int(call.args, "toleranceCents") ?? 0 },
        );
        // Offsets become worksheet row numbers the reviewer can actually click.
        const base = startRowOf(res.address);
        const toSheetRow = (r: number) => base + r + 1;
        return ok(call, {
          matchedPairs: summary.matchedPairs,
          glTotal: (summary.sumACents / 100).toFixed(2),
          bankTotal: (summary.sumBCents / 100).toFixed(2),
          residual: (summary.residualCents / 100).toFixed(2),
          balanced: summary.residualCents === 0,
          likelyTransposition: summary.likelyTransposition,
          unmatchedGlRows: summary.unmatchedA.map(toSheetRow),
          unmatchedBankRows: summary.unmatchedB.map(toSheetRow),
          sampleMatches: summary.matches.slice(0, 10).map((m) => ({
            glRow: toSheetRow(m.aRow),
            bankRow: toSheetRow(m.bRow),
            amount: (m.amountCents / 100).toFixed(2),
          })),
          unreadableCells: summary.parseFailures.map((f) => ({
            row: toSheetRow(f.row),
            side: f.side === "A" ? "GL" : "bank",
            value: f.raw,
          })),
          summary: summary.text,
        });
      }

      case "aggregate_range": {
        const address = str(call.args, "address");
        const groupBy = int(call.args, "groupBy");
        const valueColumn = int(call.args, "valueColumn");
        if (!address) return fail(call, "aggregate_range needs an `address`.");
        if (groupBy === null || valueColumn === null) {
          return fail(call, "aggregate_range needs integer `groupBy` and `valueColumn` offsets within the address.");
        }
        if (groupBy === valueColumn) return fail(call, "groupBy and valueColumn are the same column.");
        const res = await host.readRange(address, ABSOLUTE_MAX_ROWS);
        if (res.truncated) {
          return fail(
            call,
            `That range has ${res.totalRows} rows, beyond the ${ABSOLUTE_MAX_ROWS}-row limit for one aggregation. Narrow the address.`,
          );
        }
        const width = Math.max(0, ...res.values.map((r) => r.length));
        if (groupBy >= width || valueColumn >= width) {
          return fail(call, `The range is ${width} column(s) wide; groupBy=${groupBy} valueColumn=${valueColumn} is out of bounds.`);
        }
        const agg = aggregateRange(res.values, groupBy, valueColumn);
        const money = (c: number | null) => (c === null ? null : (c / 100).toFixed(2));
        return ok(call, {
          address: res.address,
          rowsGrouped: agg.rowCount,
          totalGroups: agg.totalGroups,
          grandSum: (agg.grandSumCents / 100).toFixed(2),
          groups: agg.groups.map((g) => ({
            key: g.key,
            count: g.count,
            sum: money(g.sumCents),
            min: money(g.minCents),
            max: money(g.maxCents),
            avg: g.parsedCount > 0 ? money(Math.round(g.sumCents / g.parsedCount)) : null,
          })),
          truncated: agg.totalGroups > agg.groups.length,
          unreadableCells: agg.parseFailures.slice(0, 20),
          unreadableCount: agg.parseFailures.length,
          summary:
            `${agg.totalGroups} group(s) over ${agg.rowCount} row(s); grand total ${(agg.grandSumCents / 100).toFixed(2)}.` +
            (agg.parseFailures.length > 0
              ? ` ${agg.parseFailures.length} amount cell(s) could not be parsed and are excluded from the sums (rows ${agg.parseFailures
                  .slice(0, 5)
                  .map((f) => f.row)
                  .join(", ")}${agg.parseFailures.length > 5 ? ", …" : ""}).`
              : ""),
        });
      }

      case "find_duplicates": {
        const address = str(call.args, "address");
        const vendorCol = int(call.args, "vendorColumn");
        const amountCol = int(call.args, "amountColumn");
        const dateCol = int(call.args, "dateColumn");
        if (!address) return fail(call, "find_duplicates needs an `address`.");
        if (vendorCol === null || amountCol === null || dateCol === null) {
          return fail(call, "find_duplicates needs integer `vendorColumn`, `amountColumn` and `dateColumn`.");
        }
        const res = await host.readRange(address, ABSOLUTE_MAX_ROWS);
        const base = startRowOf(res.address);
        const rows = res.values.slice(1).map((r) => ({
          vendor: String(r[vendorCol] ?? ""),
          amountCents: Math.round(Number(String(r[amountCol] ?? "0").replace(/[^0-9.-]/g, "")) * 100),
          date: String(r[dateCol] ?? ""),
        }));
        const dups = findDuplicates(rows, { dateWindowDays: int(call.args, "dateWindowDays") ?? 3 });
        return ok(call, {
          count: dups.length,
          // +2: skip the header row, then convert to 1-based sheet numbering.
          duplicates: dups.slice(0, 50).map((d) => ({
            rowA: base + d.a + 2,
            rowB: base + d.b + 2,
            vendor: rows[d.a]?.vendor,
            amount: ((rows[d.a]?.amountCents ?? 0) / 100).toFixed(2),
            reason: d.reason,
          })),
          truncated: dups.length > 50,
        });
      }

      case "propose_write": {
        const address = str(call.args, "address");
        const note = str(call.args, "note") ?? "Proposed change";
        const raw = call.args.values;
        if (!address) return fail(call, "propose_write needs an `address`.");
        if (!Array.isArray(raw) || raw.length === 0) {
          return fail(call, "propose_write needs a non-empty `values` array of rows.");
        }
        if (!raw.every((r) => Array.isArray(r))) {
          return fail(call, "`values` must be an array of arrays, one inner array per row.");
        }
        const values = raw as CellValue[][];
        const width = values[0]?.length ?? 0;
        if (!values.every((r) => r.length === width)) {
          return fail(call, "Every row in `values` must have the same number of cells.");
        }
        // Formula cells must arrive as strings; a number can never be a formula.
        for (const row of values) {
          for (const v of row) {
            if (typeof v === "number" && String(v).startsWith("=")) {
              return fail(call, "A numeric value cannot start with '='; send formulas as strings.");
            }
          }
        }
        // The staged write is applied through the host's `formulas` channel, so
        // any string beginning with "=" lands as a live, recalculating formula
        // and every other value lands as a literal — one assignment, no clobber.
        const formulaCells = values.reduce(
          (n, row) => n + row.filter((v) => typeof v === "string" && v.trim().startsWith("=")).length,
          0,
        );
        let before: CellValue[][] = [];
        try {
          before = (await host.readRange(address, values.length)).values;
        } catch {
          before = []; // a diff without the "before" half is still worth showing
        }
        const write: PendingWrite = {
          id: `w${++writeSeq}`,
          address,
          note,
          values,
          before,
        };
        stageWrite(write);
        return ok(call, {
          staged: true,
          address,
          rows: values.length,
          columns: width,
          formulaCells: formulaCells > 0 ? formulaCells : undefined,
          message:
            "Shown to the user as a diff awaiting their approval. The sheet is unchanged until they accept. Tell the user what you have proposed and why — do not claim it has been applied." +
            (formulaCells > 0
              ? ` ${formulaCells} cell(s) begin with '=' and will be written as live formulas the sheet recalculates.`
              : ""),
        });
      }

      case "sort_range": {
        const address = str(call.args, "address");
        const column = int(call.args, "column");
        const dirRaw = str(call.args, "direction") ?? "asc";
        if (!address) return fail(call, "sort_range needs an `address`, e.g. \"A1:D200\".");
        if (column === null || column < 0) {
          return fail(call, "sort_range needs integer `column` — the zero-based offset within the address.");
        }
        if (dirRaw !== "asc" && dirRaw !== "desc") {
          return fail(call, "`direction` must be \"asc\" or \"desc\".");
        }
        const res = await host.readRange(address, ABSOLUTE_MAX_ROWS);
        if (res.truncated) {
          return fail(call, `Range has ${res.totalRows} rows, past the ${ABSOLUTE_MAX_ROWS}-row ceiling. Narrow the address.`);
        }
        const width = Math.max(0, ...res.values.map((r) => r.length));
        if (column >= width) {
          return fail(call, `Column offset ${column} is outside ${address} (${width} columns). Use describeColumns-style offsets from the range's left edge.`);
        }
        if (res.values.length <= 1) {
          return fail(call, "Nothing to sort: the range has no data rows below its header.");
        }
        const sorted = sortRangeValues(res.values, column, dirRaw);
        const note = str(call.args, "note") ?? `Sort ${address} by column ${column + 1} (${dirRaw})`;
        const write: PendingWrite = {
          id: `w${++writeSeq}`,
          address,
          note,
          values: sorted,
          before: res.values,
        };
        stageWrite(write);
        return ok(call, {
          staged: true,
          address,
          rows: sorted.length - 1,
          columns: width,
          sortBy: column,
          direction: dirRaw,
          message:
            "Shown to the user as a before/after diff awaiting their approval. The sheet is unchanged until they accept. Tell the user what you have proposed and why — do not claim it has been applied.",
        });
      }
      case "propose_replace": {
        const address = str(call.args, "address");
        const findText = str(call.args, "findText");
        const replaceText = str(call.args, "replaceText");
        const matchCase = call.args.matchCase === true;
        const matchEntireCell = call.args.matchEntireCell === true;
        const note = str(call.args, "note");
        if (!address) return fail(call, "propose_replace needs an `address`, e.g. \"A1:D200\".");
        if (!findText) return fail(call, "propose_replace needs the `findText` to search for.");
        if (replaceText === null) return fail(call, "propose_replace needs the `replaceText` to replace matches with.");
        const res = await host.readRange(address, ABSOLUTE_MAX_ROWS);
        if (res.truncated) {
          return fail(call, `Range has ${res.totalRows} rows, past the ${ABSOLUTE_MAX_ROWS}-row ceiling. Narrow the address.`);
        }
        let matchCount = 0;
        const newValues = res.values.map((row) =>
          row.map((cell) => {
            const cellStr = cell === null || cell === undefined ? "" : String(cell);
            const flags = matchCase ? "g" : "gi";
            const pattern = findText.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
            const re = new RegExp(matchEntireCell ? `^${pattern}$` : pattern, flags);
            const replacement = replaceText.replace(/\$/g, () => "$$");
            const replaced = cellStr.replace(re, replacement);
            if (replaced !== cellStr) {
              matchCount++;
              return replaced;
            }
            return cell;
          })
        );
        const defaultNote = note ?? `Replace "${findText}" with "${replaceText}" in ${address}`;
        const write: PendingWrite = {
          id: `w${++writeSeq}`,
          address,
          note: defaultNote,
          values: newValues,
          before: res.values,
        };
        stageWrite(write);
        return ok(call, {
          staged: true,
          address,
          matchCount,
          message:
            `Shown to the user as a before/after diff awaiting their approval. ${matchCount} cell(s) would change. Tell the user what you have proposed and why — do not claim it has been applied.`,
        });
      }
      case "propose_clear_range": {
        const address = str(call.args, "address");
        if (!address) return fail(call, "propose_clear_range needs an `address`, e.g. \"A1:D200\".");
        const res = await host.readRange(address, ABSOLUTE_MAX_ROWS);
        if (res.truncated) {
          return fail(call, `Range has ${res.totalRows} rows, past the ${ABSOLUTE_MAX_ROWS}-row ceiling. Narrow the address.`);
        }
        const clearedCount = res.values.reduce(
          (n, row) => n + row.filter((cell) => cell !== null && cell !== undefined && cell !== "").length,
          0
        );
        const newValues = res.values.map((row) => row.map(() => null));
        const note = str(call.args, "note") ?? `Clear contents of ${address}`;
        const write: PendingWrite = {
          id: `w${++writeSeq}`,
          address,
          note,
          values: newValues,
          before: res.values,
        };
        stageWrite(write);
        return ok(call, {
          staged: true,
          address,
          clearedCount,
          message:
            `Shown to the user as a before/after diff awaiting their approval. ${clearedCount} non-empty cell(s) would be cleared. Only contents are cleared — formatting and notes stay. Tell the user what you have proposed and why — do not claim it has been applied.`,
        });
      }
      case "propose_freeze_panes": {
        const address = str(call.args, "address");
        const unfreeze = call.args.unfreeze === true;
        if (!address) {
          return fail(call, 'propose_freeze_panes needs an `address`, e.g. "B2" to freeze row 1 and column A (or unfreeze: true).');
        }
        if (!unfreeze) {
          const bare = address.includes("!") ? address.slice(address.indexOf("!") + 1) : address;
          if (bare.includes(":")) {
            return fail(call, 'propose_freeze_panes freezes at ONE cell; drop the range and name the cell, e.g. "B2".');
          }
        }
        if (!host.getFreezePanes || !host.setFreezePanes) {
          return fail(call, "This host does not support freezing panes.");
        }
        const previousState = await host.getFreezePanes();
        const frozenRows = unfreeze ? 0 : startRowOf(address);
        const frozenColumns = unfreeze ? 0 : startColumnOf(address);
        const note =
          str(call.args, "note") ??
          (unfreeze ? "Unfreeze panes" : `Freeze panes above and left of ${address}`);
        const pending: PendingFreezePanes = {
          id: `f${++writeSeq}`,
          address,
          note,
          previousState,
          newState: { frozen: !unfreeze, frozenRows, frozenColumns },
        };
        stageFreezePanes?.(pending);
        return ok(call, {
          staged: true,
          address,
          unfreeze,
          frozenRows,
          frozenColumns,
          message:
            `Shown to the user as a proposal awaiting their approval. ${unfreeze ? "All frozen panes would be removed." : `${frozenRows} row(s) and ${frozenColumns} column(s) would be frozen.`} Tell the user what you have proposed and why — do not claim it has been applied.`,
        });
      }
      case "propose_hyperlink": {
        const address = str(call.args, "address");
        const url = str(call.args, "url");
        const text = str(call.args, "text");
        const remove = call.args.remove === true;
        const note = str(call.args, "note");
        if (!address) {
          return fail(call, "propose_hyperlink needs an `address`, e.g. \"B2\" or \"Sheet2!B2\".");
        }
        const bare = address.includes("!") ? address.slice(address.indexOf("!") + 1) : address;
        if (bare.includes(":")) {
          return fail(call, "propose_hyperlink works on ONE cell only; drop the range and name the cell, e.g. \"B2\".");
        }
        if (!remove && !url) {
          return fail(call, "propose_hyperlink needs the `url` to set unless `remove` is true.");
        }
        if (!host.getHyperlink || !host.applyHyperlink || !host.revertHyperlink) {
          return fail(call, "This host does not support hyperlinks.");
        }
        const previousState = await host.getHyperlink?.(address) ?? { url: null, text: null };
        const newUrl = remove ? null : url;
        const newText = remove ? null : (text ?? url);
        const pending: PendingHyperlink = {
          id: `h${++writeSeq}`,
          address,
          note: note ?? (remove ? `Remove hyperlink from ${address}` : `Set hyperlink to ${url}`),
          previousState,
          newState: { url: newUrl, text: newText },
        };
        stageHyperlink?.(pending);
        return ok(call, {
          staged: true,
          address,
          url: newUrl,
          text: newText,
          remove,
          message:
            "Shown to the user as a proposal awaiting their approval. " +
            (remove
              ? "Hyperlink would be removed."
              : `Hyperlink would be set to ${newUrl} with display text ${newText ?? "(same as URL)"}.`) +
            " Tell the user what you have proposed and why — do not claim it has been applied.",
        });
      }
      case "propose_comment": {
        const address = str(call.args, "address");
        const text = str(call.args, "text");
        const remove = call.args.remove === true;
        const note = str(call.args, "note");
        if (!address) {
          return fail(call, "propose_comment needs an `address`, e.g. \"B2\" or \"Sheet2!B2\".");
        }
        const bare = address.includes("!") ? address.slice(address.indexOf("!") + 1) : address;
        if (bare.includes(":")) {
          return fail(call, "propose_comment works on ONE cell only; drop the range and name the cell, e.g. \"B2\".");
        }
        if (!remove && !text) {
          return fail(call, "propose_comment needs the comment `text` unless `remove` is true.");
        }
        if (!host.getComment || !host.applyComment || !host.revertComment) {
          return fail(call, "This host does not support cell comments.");
        }
        const previousState = await host.getComment?.(address) ?? { text: null };
        const newText = remove ? null : text;
        const pending: PendingComment = {
          id: `cm${++writeSeq}`,
          address,
          note: note ?? (remove ? `Delete the comment on ${address}` : `Add a comment on ${address}`),
          previousState,
          newState: { text: newText },
        };
        stageComment?.(pending);
        return ok(call, {
          staged: true,
          address,
          text: newText,
          remove,
          message:
            "Shown to the user as a proposal awaiting their approval. " +
            (remove
              ? "The cell's comment would be deleted."
              : "A threaded comment would be added to the cell.") +
            " Tell the user what you have proposed and why — do not claim it has been applied.",
        });
      }
      case "propose_merge_range": {
        const address = str(call.args, "address");
        const modeStr = str(call.args, "mode");
        const note = str(call.args, "note");
        if (!address) {
          return fail(call, "propose_merge_range needs an `address`, e.g. \"B2:D4\" or \"Sheet2!B2:D4\".");
        }
        if (modeStr !== "merge" && modeStr !== "unmerge") {
          return fail(call, "propose_merge_range needs `mode` set to \"merge\" or \"unmerge\".");
        }
        const mode = modeStr;
        if (!host.getMergeState || !host.applyMerge || !host.revertMerge) {
          return fail(call, "This host does not support merge/unmerge.");
        }
        if (mode === "merge") {
          const res = await host.readRange(address, ABSOLUTE_MAX_ROWS);
          if (res.truncated) {
            return fail(call, `Range has ${res.totalRows} rows, past the ${ABSOLUTE_MAX_ROWS}-row ceiling. Narrow the address.`);
          }
          const width = Math.max(0, ...res.values.map((r) => r.length));
          for (let r = 0; r < res.values.length; r++) {
            for (let c = 0; c < width; c++) {
              if (r === 0 && c === 0) continue; // top-left keeps its value
              const cell = res.values[r]?.[c];
              if (cell !== null && cell !== undefined && cell !== "") {
                return fail(call, "Merge would discard non-empty cells outside the top-left cell. Clear them first or choose a smaller range.");
              }
            }
          }
        }
        const previousState = await host.getMergeState(address);
        const pending: PendingMerge = {
          id: `m${++writeSeq}`,
          address,
          note: note ?? (mode === "merge" ? `Merge ${address}` : `Unmerge ${address}`),
          mode,
          previousState,
        };
        stageMerge?.(pending);
        return ok(call, {
          staged: true,
          address,
          mode,
          message:
            `Shown to the user as a proposal awaiting their approval. The range would be ${mode === "merge" ? "merged into its top-left cell" : "unmerged into individual cells"}.` +
            " Tell the user what you have proposed and why — do not claim it has been applied.",
        });
      }
      case "propose_autofilter": {
        const address = str(call.args, "address");
        const modeStr = str(call.args, "mode");
        const note = str(call.args, "note");
        if (!address) {
          return fail(call, "propose_autofilter needs an `address`, e.g. \"A1:D200\" or \"Sheet2!A1:D200\".");
        }
        if (modeStr !== "apply" && modeStr !== "clear") {
          return fail(call, "propose_autofilter needs `mode` set to \"apply\" or \"clear\".");
        }
        const mode = modeStr;
        // Refuse obviously invalid ranges before touching the host.
        const bare = address.includes("!") ? address.slice(address.indexOf("!") + 1) : address;
        if (!/^\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?$/.test(bare)) {
          return fail(call, `\`${address}\` is not a valid A1-style range, e.g. "A1:D200" or "Sheet2!A1:D200".`);
        }
        if (!host.getAutoFilterState || !host.applyAutoFilter || !host.revertAutoFilter) {
          return fail(call, "This host does not support AutoFilter.");
        }
        const previousState = await host.getAutoFilterState(address);
        const pending: PendingAutoFilter = {
          id: `af${++writeSeq}`,
          address,
          note: note ?? (mode === "apply" ? `AutoFilter ${address}` : `Clear AutoFilter`),
          mode,
          previousState,
        };
        stageAutoFilter?.(pending);
        return ok(call, {
          staged: true,
          address,
          mode,
          message:
            `Shown to the user as a proposal awaiting their approval. The worksheet's AutoFilter would be ${mode === "apply" ? `applied to ${address} (its first row becomes the filter header)` : "cleared"}.` +
            " Tell the user what you have proposed and why — do not claim it has been applied.",
        });
      }
      case "propose_data_validation": {
        const address = str(call.args, "address");
        const modeStr = str(call.args, "mode");
        const note = str(call.args, "note");
        if (!address) {
          return fail(call, "propose_data_validation needs an `address`, e.g. \"B2:B20\" or \"Sheet2!B2:B20\".");
        }
        if (modeStr !== "list" && modeStr !== "clear") {
          return fail(call, "propose_data_validation needs `mode` set to \"list\" or \"clear\".");
        }
        const mode = modeStr;
        // Refuse obviously invalid ranges before touching the host.
        const bare = address.includes("!") ? address.slice(address.indexOf("!") + 1) : address;
        if (!/^\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?$/.test(bare)) {
          return fail(call, `\`${address}\` is not a valid A1-style range, e.g. "B2:B20" or "Sheet2!B2:B20".`);
        }
        if (!host.getDataValidationState || !host.applyDataValidation || !host.revertDataValidation) {
          return fail(call, "This host does not support data validation.");
        }
        const items: string[] = [];
        if (mode === "list") {
          if (!Array.isArray(call.args.items) || call.args.items.length === 0) {
            return fail(call, "propose_data_validation needs a non-empty `items` array when mode is \"list\".");
          }
          if (call.args.items.length > 50) {
            return fail(call, "propose_data_validation `items` supports at most 50 entries.");
          }
          for (const raw of call.args.items) {
            if (typeof raw !== "string" || raw.trim() === "") {
              return fail(call, "Each entry in `items` must be a non-empty string.");
            }
            if (raw.includes(",")) {
              return fail(call, "Entries in `items` cannot contain commas.");
            }
            if (raw.length > 255) {
              return fail(call, "Each entry in `items` must be 255 characters or fewer.");
            }
            items.push(raw);
          }
        }
        const allowBlank = call.args.allowBlank === true;
        const previousState = await host.getDataValidationState(address);
        const pending: PendingDataValidation = {
          id: `dv${++writeSeq}`,
          address,
          note: note ?? (mode === "list" ? `Add dropdown list to ${address}` : `Clear data validation from ${address}`),
          mode,
          items,
          allowBlank,
          previousState,
        };
        stageDataValidation?.(pending);
        return ok(call, {
          staged: true,
          address,
          mode,
          items: mode === "list" ? items : undefined,
          allowBlank: mode === "list" ? allowBlank : undefined,
          message:
            `Shown to the user as a proposal awaiting their approval. The range would ${mode === "list" ? `get a dropdown list with ${items.length} choice(s)` : "have its data validation cleared"}.` +
            " Tell the user what you have proposed and why — do not claim it has been applied.",
        });
      }
      case "propose_insert_rows": {
        const address = str(call.args, "address");
        const atRow = int(call.args, "atRow");
        const count = int(call.args, "count") ?? 1;
        if (!address) return fail(call, "propose_insert_rows needs an `address`, e.g. \"A1:D200\".");
        if (atRow === null || atRow < 0) {
          return fail(call, "propose_insert_rows needs integer `atRow` — the zero-based row offset within the address where the blank rows go.");
        }
        if (count === null || count < 1 || count > 1000) {
          return fail(call, "propose_insert_rows needs integer `count` between 1 and 1000.");
        }
        const res = await host.readRange(address, ABSOLUTE_MAX_ROWS);
        if (res.truncated) {
          return fail(call, `Range has ${res.totalRows} rows, past the ${ABSOLUTE_MAX_ROWS}-row ceiling. Narrow the address.`);
        }
        if (atRow > res.values.length) {
          return fail(call, `\`atRow\`=${atRow} is past the end of ${address} (${res.values.length} rows).`);
        }
        const width = Math.max(0, ...res.values.map((r) => r.length));
        const after = insertRowsValues(res.values, atRow, count);
        const note = str(call.args, "note") ?? `Insert ${count} row(s) in ${address}`;
        const write: PendingWrite = {
          id: `w${++writeSeq}`,
          address,
          note,
          values: after,
          before: res.values,
        };
        stageWrite(write);
        return ok(call, {
          staged: true,
          address,
          inserted: count,
          atRow,
          columns: width,
          message:
            "Shown to the user as a before/after diff awaiting their approval. The sheet is unchanged until they accept. Tell the user what you have proposed and why — do not claim it has been applied.",
        });
      }

      case "propose_delete_rows": {
        const address = str(call.args, "address");
        const fromRow = int(call.args, "fromRow");
        const toRow = int(call.args, "toRow");
        if (!address) return fail(call, "propose_delete_rows needs an `address`, e.g. \"A1:D200\".");
        if (fromRow === null || fromRow < 0) {
          return fail(call, "propose_delete_rows needs integer `fromRow` — the zero-based offset of the first row to delete.");
        }
        if (toRow === null || toRow < 0) {
          return fail(call, "propose_delete_rows needs integer `toRow` — the zero-based offset of the last row to delete (inclusive).");
        }
        const res = await host.readRange(address, ABSOLUTE_MAX_ROWS);
        if (res.truncated) {
          return fail(call, `Range has ${res.totalRows} rows, past the ${ABSOLUTE_MAX_ROWS}-row ceiling. Narrow the address.`);
        }
        if (fromRow === 0) {
          return fail(call, "The first row of the range is treated as its header and cannot be deleted; start at fromRow=1.");
        }
        if (toRow < fromRow || toRow >= res.values.length) {
          return fail(call, `\`toRow\`=${toRow} is out of range for ${address} (${res.values.length} rows) or below \`fromRow\`=${fromRow}.`);
        }
        const width = Math.max(0, ...res.values.map((r) => r.length));
        const after = deleteRowsValues(res.values, fromRow, toRow);
        const note = str(call.args, "note") ?? `Delete ${toRow - fromRow + 1} row(s) from ${address}`;
        const write: PendingWrite = {
          id: `w${++writeSeq}`,
          address,
          note,
          values: after,
          before: res.values,
        };
        stageWrite(write);
        return ok(call, {
          staged: true,
          address,
          deleted: toRow - fromRow + 1,
          fromRow,
          toRow,
          columns: width,
          message:
            "Shown to the user as a before/after diff awaiting their approval. The sheet is unchanged until they accept. Tell the user what you have proposed and why — do not claim it has been applied.",
        });
      }

      case "propose_insert_columns": {
        const address = str(call.args, "address");
        const atColumn = int(call.args, "atColumn");
        const count = int(call.args, "count") ?? 1;
        if (!address) return fail(call, "propose_insert_columns needs an `address`, e.g. \"A1:D200\".");
        if (atColumn === null || atColumn < 0) {
          return fail(call, "propose_insert_columns needs integer `atColumn` — the zero-based column offset within the address where the blank columns go.");
        }
        if (count === null || count < 1 || count > 500) {
          return fail(call, "propose_insert_columns needs integer `count` between 1 and 500.");
        }
        const res = await host.readRange(address, ABSOLUTE_MAX_ROWS);
        if (res.truncated) {
          return fail(call, `Range has ${res.totalRows} rows, past the ${ABSOLUTE_MAX_ROWS}-row ceiling. Narrow the address.`);
        }
        const width = Math.max(0, ...res.values.map((r) => r.length));
        if (atColumn > width) {
          return fail(call, `\`atColumn\`=${atColumn} is past the end of ${address} (${width} columns).`);
        }
        const after = insertColumnsValues(res.values, atColumn, count);
        const note = str(call.args, "note") ?? `Insert ${count} column(s) in ${address}`;
        const write: PendingWrite = {
          id: `w${++writeSeq}`,
          address,
          note,
          values: after,
          before: res.values,
        };
        stageWrite(write);
        return ok(call, {
          staged: true,
          address,
          inserted: count,
          atColumn,
          columns: width + count,
          message:
            "Shown to the user as a before/after diff awaiting their approval. The sheet is unchanged until they accept. Tell the user what you have proposed and why — do not claim it has been applied.",
        });
      }

      case "propose_delete_columns": {
        const address = str(call.args, "address");
        const fromColumn = int(call.args, "fromColumn");
        const toColumn = int(call.args, "toColumn");
        if (!address) return fail(call, "propose_delete_columns needs an `address`, e.g. \"A1:D200\".");
        if (fromColumn === null || fromColumn < 0) {
          return fail(call, "propose_delete_columns needs integer `fromColumn` — the zero-based offset of the first column to delete.");
        }
        if (toColumn === null || toColumn < 0) {
          return fail(call, "propose_delete_columns needs integer `toColumn` — the zero-based offset of the last column to delete (inclusive).");
        }
        const res = await host.readRange(address, ABSOLUTE_MAX_ROWS);
        if (res.truncated) {
          return fail(call, `Range has ${res.totalRows} rows, past the ${ABSOLUTE_MAX_ROWS}-row ceiling. Narrow the address.`);
        }
        const width = Math.max(0, ...res.values.map((r) => r.length));
        if (toColumn < fromColumn || toColumn >= width) {
          return fail(call, `\`toColumn\`=${toColumn} is out of range for ${address} (${width} columns) or below \`fromColumn\`=${fromColumn}.`);
        }
        if (toColumn - fromColumn + 1 >= width) {
          return fail(call, `Deleting columns ${fromColumn}..${toColumn} would remove ALL ${width} columns of ${address}. Leave at least one column.`);
        }
        const after = deleteColumnsValues(res.values, fromColumn, toColumn);
        const note = str(call.args, "note") ?? `Delete ${toColumn - fromColumn + 1} column(s) from ${address}`;
        const write: PendingWrite = {
          id: `w${++writeSeq}`,
          address,
          note,
          values: after,
          before: res.values,
        };
        stageWrite(write);
        return ok(call, {
          staged: true,
          address,
          deleted: toColumn - fromColumn + 1,
          fromColumn,
          toColumn,
          columns: width - (toColumn - fromColumn + 1),
          message:
            "Shown to the user as a before/after diff awaiting their approval. The sheet is unchanged until they accept. Tell the user what you have proposed and why — do not claim it has been applied.",
        });
      }

      case "propose_chart": {
        const address = str(call.args, "address");
        const chartType = str(call.args, "chartType");
        const title = str(call.args, "title") ?? undefined;
        const VALID = ["column", "bar", "line", "pie"];
        if (!address) return fail(call, "propose_chart needs an `address` (the data range to chart).");
        if (!chartType || !VALID.includes(chartType)) {
          return fail(call, `propose_chart needs a \`chartType\` of ${VALID.map((v) => `"${v}"`).join(", ")}.`);
        }
        const chart: PendingChart = {
          id: `c${++writeSeq}`,
          address,
          chartType: chartType as PendingChart["chartType"],
          title,
        };
        stageChart(chart);
        return ok(call, {
          staged: true,
          address,
          chartType,
          title,
          message:
            "Shown to the user as a chart proposal awaiting their approval. No chart exists until they accept. Tell the user what you have proposed — do not claim it has been inserted.",
        });
      }

      case "create_table": {
        const address = str(call.args, "address");
        if (!address) return fail(call, "create_table needs an `address`.");
        const hasHeaders = call.args.hasHeaders !== false;
        const res = await host.createTable(address, hasHeaders);
        return ok(call, { created: true, address: res.address, hasHeaders });
      }

      case "propose_format": {
        const address = str(call.args, "address");
        if (!address) return fail(call, "propose_format needs an `address`, e.g. \"B2:B99\".");
        const note = str(call.args, "note") ?? "Proposed formatting";
        const rawFormat = (call.args.format ?? {}) as Record<string, unknown>;
        const format: FormatSpec = {};
        if (rawFormat.fill !== undefined) format.fill = String(rawFormat.fill).trim();
        if (rawFormat.fontColor !== undefined) format.fontColor = String(rawFormat.fontColor).trim();
        if (rawFormat.bold !== undefined) format.bold = rawFormat.bold === true;
        if (rawFormat.italic !== undefined) format.italic = rawFormat.italic === true;
        if (typeof rawFormat.numberFormat === "string") format.numberFormat = rawFormat.numberFormat.trim();

        let conditional: ConditionalSpec | undefined;
        const rawCond = call.args.conditional as Record<string, unknown> | undefined;
        if (rawCond && typeof rawCond === "object") {
          const rawStyle = (rawCond.style ?? {}) as Record<string, unknown>;
          conditional = {
            when: rawCond.when as ConditionalSpec["when"],
            style: {
              fill: rawStyle.fill === undefined ? undefined : String(rawStyle.fill).trim(),
              fontColor: rawStyle.fontColor === undefined ? undefined : String(rawStyle.fontColor).trim(),
              bold: rawStyle.bold === undefined ? undefined : rawStyle.bold === true,
            },
          };
        }

        const problems = formatProblems(format, conditional);
        if (problems.length > 0) return fail(call, problems.join(" "));

        const pending: PendingFormat = { id: `f${++writeSeq}`, address, note, format, conditional };
        stageFormat?.(pending);
        return ok(call, {
          staged: true,
          address,
          format,
          conditional,
          message:
            "Shown to the user as a formatting preview awaiting their approval. The sheet is unchanged until they accept. Say you have proposed the formatting — do not claim it is applied.",
        });
      }

      case "manage_sheets": {
        const action = str(call.args, "action");
        const name = str(call.args, "name");
        const newName = str(call.args, "newName");
        if (!action) return fail(call, "manage_sheets needs an `action` (create|rename|delete).");
        if (!name) return fail(call, "manage_sheets needs a `name`.");
        if (action === "create") {
          if (!host.addWorksheet) return fail(call, "This host does not support creating sheets.");
          await host.addWorksheet(name);
          return ok(call, { created: true, name });
        }
        if (action === "rename") {
          if (!newName) return fail(call, "manage_sheets rename needs a `newName`.");
          const note = `Rename sheet "${name}" to "${newName}"`;
          const pending: PendingSheetRename = {
            id: `sr${++writeSeq}`,
            oldName: name,
            newName: newName,
            note,
          };
          stageSheetRename?.(pending);
          return ok(call, {
            staged: true,
            action: "rename",
            oldName: name,
            newName: newName,
            note,
            message:
              "Shown to the user as a rename proposal awaiting their approval. The sheet is unchanged until they accept. Tell the user what you have proposed and why — do not claim it has been applied.",
          });
        }
        if (action === "delete") {
          const names = await host.getSheetNames();
          if (names.length <= 1) {
            return fail(call, "Cannot delete the last remaining sheet.");
          }
          const note = `Delete sheet "${name}"`;
          const pending: PendingSheetDelete = {
            id: `sd${++writeSeq}`,
            name: name,
            note,
          };
          stageSheetDelete?.(pending);
          return ok(call, {
            staged: true,
            action: "delete",
            name: name,
            note,
            message:
              "Shown to the user as a delete proposal awaiting their approval. The sheet is unchanged until they accept. Tell the user what you have proposed and why — do not claim it has been applied.",
          });
        }
        return fail(call, `Unknown action "${action}" for manage_sheets.`);
      }

      default:
        return fail(call, `Unknown tool "${call.name}".`);
    }
  };
}
