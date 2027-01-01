/**
 * The live Excel implementation of Host.
 *
 * Structural types again, deliberately: CI has no Office host, and the ambient
 * @microsoft/office-js globals do not type-check without one. The real
 * Excel.OfficeExtension objects satisfy these shapes at runtime.
 *
 * Two rules this file exists to enforce:
 *   1. Every read is intersected with the used range. A user clicking a column
 *      header selects 1,048,576 rows, and marshalling that across the Office.js
 *      bridge hangs the task pane.
 *   2. Writes go through `formulas` alone, never `values` and `formulas` in the
 *      same sync. Assigning both applies the second over the whole rectangle,
 *      blanking every cell the first one filled.
 */

import type {
  CellValue,
  ChartKind,
  ConditionalSpec,
  FormulaReadResult,
  Host,
  PendingChart,
  PendingFormat,
  PendingFreezePanes,
  PendingHyperlink,
  PendingNote,
  PendingWrite,
  NotesReadResult,
  FreezeState,
  HyperlinkState,
  CommentState,
  PendingComment,
  AppliedComment,
  MergeState,
  PendingMerge,
  AppliedMerge,
  AutoFilterState,
  PendingAutoFilter,
  AppliedAutoFilter,
  DataValidationState,
  PendingDataValidation,
  AppliedDataValidation,
  RawSheetContext,
  ReadResult,
} from "./executor.js";

// Re-exported so App.tsx can name the applied-comment type alongside its peers.
export type { AppliedComment };

interface Loadable {
  load(props: string): void;
}

interface RangeCollectionLike extends Loadable {
  areaCount: number;
}

interface RangeFormatLike {
  autofitColumns(): void;
  fill: { color: string };
  font: { color: string; bold: boolean; italic: boolean };
  numberFormat: string[][];
}

interface ConditionalFormatLike {
  id: string;
  delete(): void;
}

interface RangeLike extends Loadable {
  address: string;
  rowIndex: number;
  columnIndex: number;
  rowCount: number;
  columnCount: number;
  values: CellValue[][];
  formulas: Array<Array<string | number | null>>;
  /** Plain-text note/comment on the range; null/empty when the cell has none. */
  comment?: string | null;
  /** Hyperlink on the range; null when the cell has none. */
  hyperlink?: { address?: string; textToDisplay?: string | null } | null;
  /** Threaded comments anchored to the range (Office.js comment channel). */
  comments?: CommentCollectionLike;
  isNullObject?: boolean;
  getIntersectionOrNullObject(other: RangeLike): RangeLike;
  /** Merged areas intersecting the range; null when the range has none (Office.js). */
  getMergedAreasOrNull?(): RangeCollectionLike | null;
  /** Merge the range into its top-left cell (pass null for a full merge). */
  merge?(across?: boolean | null): void;
  /** Split a merged area back into individual cells. */
  unmerge?(): void;
  format: RangeFormatLike;
  /** Data validation rules on the range (Office.js dataValidation channel). */
  dataValidation?: DataValidationLike;
  conditionalFormats: {
    add(...args: unknown[]): ConditionalFormatLike;
    getItem(id: string): ConditionalFormatLike;
  };
}

interface CommentLike extends Loadable {
  /** The comment's plain text (settable — replaces the whole comment text). */
  content: string;
  delete(): void;
}

interface CommentCollectionLike extends Loadable {
  items: CommentLike[];
  add(text: string, author?: string, date?: Date): CommentLike;
}

/** Minimal shape of worksheet.autoFilter used by the AutoFilter tool. */
interface AutoFilterLike extends Loadable {
  criteria?: unknown[][];
  apply(range: RangeLike): void;
  clear(): void;
}

/** Minimal shape of range.dataValidation used by the data-validation tool. */
interface DataValidationLike extends Loadable {
  type?: string;
  ignoreBlanks?: boolean;
  rule?: { list?: { inCellDropDown?: boolean; source?: string } } | null;
  clear(): void;
}

interface SheetLike extends Loadable {
  name: string;
  getUsedRangeOrNullObject(): RangeLike;
  getRange(address: string): RangeLike;
  getRangeByIndexes(row: number, col: number, rows: number, cols: number): RangeLike;
  tables: { load(p: string): void; items: Array<{ name: string; getRange(): RangeLike }> };
  charts: { add(type: string, range: RangeLike): { title: { text: string } } };
  freezePanes: {
    freezeAt(location: string): void;
    unfreeze(): void;
    getLocationOrNullObject(): RangeLike;
  };
  autoFilter: AutoFilterLike;
}

interface ContextLike {
  workbook: {
    worksheets: {
      getActiveWorksheet(): SheetLike;
      getItem(name: string): SheetLike;
      load(props: string): void;
      items: SheetLike[];
    };
    getSelectedRange(): RangeLike;
    tables: { add(range: RangeLike, hasHeaders: boolean): { name: string; getRange(): RangeLike } };
  };
  sync(): Promise<unknown>;
}

interface ExcelLike {
  run<T>(cb: (ctx: ContextLike) => Promise<T>): Promise<T>;
}

/** The Excel namespace, or null when running as a plain web page. */
export function getExcel(): ExcelLike | null {
  const g = globalThis as { Excel?: ExcelLike };
  return g.Excel ?? null;
}

export function isInExcel(): boolean {
  return getExcel() !== null;
}

function excelOrThrow(): ExcelLike {
  const e = getExcel();
  if (!e) {
    throw new Error("Not running inside Excel, so the worksheet is unavailable.");
  }
  return e;
}

/**
 * Split an optional sheet-qualified address ("Sheet2!A1:C10") into its sheet
 * name and plain range. A bare range resolves to the active sheet (null).
 */
export function splitQualifiedAddress(address: string): { sheetName: string | null; range: string } {
  const pos = address.indexOf("!");
  if (pos < 0) return { sheetName: null, range: address };
  return { sheetName: address.substring(0, pos), range: address.substring(pos + 1) };
}

/** Bounded read: clip to the used range, then cap rows. */
function clip(
  sheet: SheetLike,
  target: RangeLike,
  used: RangeLike,
  maxRows: number,
): { range: RangeLike; totalRows: number; truncated: boolean } | null {
  if (used.isNullObject) return null;
  const top = Math.max(target.rowIndex, used.rowIndex);
  const left = Math.max(target.columnIndex, used.columnIndex);
  const bottom = Math.min(target.rowIndex + target.rowCount, used.rowIndex + used.rowCount);
  const right = Math.min(target.columnIndex + target.columnCount, used.columnIndex + used.columnCount);
  const totalRows = bottom - top;
  const cols = right - left;
  if (totalRows <= 0 || cols <= 0) return null;
  const rows = Math.min(totalRows, maxRows);
  return {
    range: sheet.getRangeByIndexes(top, left, rows, cols),
    totalRows,
    truncated: rows < totalRows,
  };
}

const USED_PROPS = "address,rowIndex,columnIndex,rowCount,columnCount,isNullObject";

/** Notes are annotations, not data: a soft cap on how far a notes read walks. */
const NOTE_MAX_ROWS = 100;

/**
 * Resolve an optional sheet-qualified address to its worksheet. A bare range
 * ("A1:C10") targets the active sheet; "Sheet2!A1:C10" targets Sheet2.
 * Returns the resolved sheet (name loaded) and the plain range address.
 */
async function resolveSheet(
  ctx: ContextLike,
  address: string,
): Promise<{ sheet: SheetLike; rangeAddress: string }> {
  const { sheetName, range } = splitQualifiedAddress(address);
  if (sheetName === null) {
    const sheet = ctx.workbook.worksheets.getActiveWorksheet();
    sheet.load("name");
    await ctx.sync();
    return { sheet, rangeAddress: range };
  }
  const worksheets = ctx.workbook.worksheets;
  worksheets.load("items/name");
  await ctx.sync();
  const sheet = worksheets.getItem(sheetName);
  sheet.load("name");
  await ctx.sync();
  return { sheet, rangeAddress: range };
}

/** Prefix a range address with the resolved sheet name, for unambiguous replies.
 *  Office.js range.address already carries the sheet ("Sheet1!A1:C3"), so strip
 *  any existing prefix before re-qualifying with the sheet we actually resolved. */
function qualify(sheet: SheetLike, address: string): string {
  const pos = address.indexOf("!");
  const bare = pos >= 0 ? address.substring(pos + 1) : address;
  return `${sheet.name}!${bare}`;
}

export const excelHost: Host = {
  async getSheetContext(sampleRows: number): Promise<RawSheetContext> {
    return excelOrThrow().run(async (ctx) => {
      const sheet = ctx.workbook.worksheets.getActiveWorksheet();
      sheet.load("name");
      const used = sheet.getUsedRangeOrNullObject();
      used.load(USED_PROPS);
      const selection = ctx.workbook.getSelectedRange();
      selection.load("address");
      sheet.tables.load("items/name");
      await ctx.sync();

      if (used.isNullObject) {
        return {
          sheetName: sheet.name,
          usedRangeAddress: null,
          rowCount: 0,
          columnCount: 0,
          selectionAddress: selection.address ?? null,
          sample: [],
          tables: [],
        };
      }

      const rows = Math.min(used.rowCount, Math.max(sampleRows, 1));
      const sample = sheet.getRangeByIndexes(used.rowIndex, used.columnIndex, rows, used.columnCount);
      sample.load("values,formulas");
      const tableRanges = sheet.tables.items.map((t) => {
        const r = t.getRange();
        r.load("address");
        return { name: t.name, range: r };
      });
      await ctx.sync();

      return {
        sheetName: sheet.name,
        usedRangeAddress: used.address,
        rowCount: used.rowCount,
        columnCount: used.columnCount,
        selectionAddress: selection.address ?? null,
        sample: sample.values ?? [],
        sampleFormulas: (sample.formulas ?? []).map((row) =>
          row.map((c) => (c === null || c === undefined ? "" : String(c))),
        ),
        tables: tableRanges.map((t) => ({ name: t.name, address: t.range.address })),
      };
    });
  },

  async readRange(address: string, maxRows: number): Promise<ReadResult> {
    return excelOrThrow().run(async (ctx) => {
      const { sheet, rangeAddress } = await resolveSheet(ctx, address);
      const target = sheet.getRange(rangeAddress);
      target.load("address,rowIndex,columnIndex,rowCount,columnCount");
      const used = sheet.getUsedRangeOrNullObject();
      used.load(USED_PROPS);
      await ctx.sync();

      const clipped = clip(sheet, target, used, maxRows);
      if (!clipped) {
        return { address: qualify(sheet, target.address), values: [], truncated: false, totalRows: 0 };
      }
      clipped.range.load("address,values");
      await ctx.sync();
      return {
        address: qualify(sheet, clipped.range.address),
        values: clipped.range.values ?? [],
        truncated: clipped.truncated,
        totalRows: clipped.totalRows,
      };
    });
  },
  async readFormulas(address: string, maxRows: number): Promise<FormulaReadResult> {
    return excelOrThrow().run(async (ctx) => {
      const { sheet, rangeAddress } = await resolveSheet(ctx, address);
      const target = sheet.getRange(rangeAddress);
      target.load("address,rowIndex,columnIndex,rowCount,columnCount");
      const used = sheet.getUsedRangeOrNullObject();
      used.load(USED_PROPS);
      await ctx.sync();

      const clipped = clip(sheet, target, used, maxRows);
      if (!clipped) {
        return { address: qualify(sheet, target.address), formulas: [], truncated: false, totalRows: 0 };
      }
      clipped.range.load("address,formulas");
      await ctx.sync();
      return {
        address: qualify(sheet, clipped.range.address),
        formulas: (clipped.range.formulas ?? []).map((row) =>
          row.map((c) => (c === null || c === undefined ? "" : String(c))),
        ),
        truncated: clipped.truncated,
        totalRows: clipped.totalRows,
      };
    });
  },

  async readNotes(address: string): Promise<NotesReadResult> {
    return excelOrThrow().run(async (ctx) => {
      const { sheet, rangeAddress } = await resolveSheet(ctx, address);
      const target = sheet.getRange(rangeAddress);
      target.load("address,rowIndex,columnIndex,rowCount,columnCount");
      const used = sheet.getUsedRangeOrNullObject();
      used.load(USED_PROPS);
      await ctx.sync();

      const clipped = clip(sheet, target, used, NOTE_MAX_ROWS);
      if (!clipped) {
        return { address: qualify(sheet, target.address), notes: [] };
      }
      // Range.comment is only meaningful for a single cell, so probe each cell.
      const probes: RangeLike[] = [];
      for (let r = 0; r < clipped.range.rowCount; r++) {
        for (let c = 0; c < clipped.range.columnCount; c++) {
          const cell = sheet.getRangeByIndexes(clipped.range.rowIndex + r, clipped.range.columnIndex + c, 1, 1);
          cell.load("address,comment");
          probes.push(cell);
        }
      }
      await ctx.sync();
      const notes = probes
        .filter((p) => typeof p.comment === "string" && p.comment.trim() !== "")
        .map((p) => ({ cell: p.address, text: (p.comment as string).trim() }));
      return { address: qualify(sheet, clipped.range.address), notes };
    });
  },

  async createTable(address: string, hasHeaders: boolean): Promise<{ address: string }> {
    return excelOrThrow().run(async (ctx) => {
      const { sheet, rangeAddress } = await resolveSheet(ctx, address);
      const range = sheet.getRange(rangeAddress);
      const table = ctx.workbook.tables.add(range, hasHeaders);
      const created = table.getRange();
      created.load("address");
      await ctx.sync();
      return { address: created.address };
    });
  },
  async getSheetNames(): Promise<string[]> {
    return excelOrThrow().run(async (ctx) => {
      const sheets = ctx.workbook.worksheets;
      sheets.load("items/name");
      await ctx.sync();
      return sheets.items.map((s) => s.name);
    });
  },
  async addWorksheet(name: string): Promise<void> {
    return excelOrThrow().run(async (ctx) => {
      const sheet = (ctx.workbook.worksheets as any).add(name);
      await ctx.sync();
    });
  },
  async renameWorksheet(oldName: string, newName: string): Promise<void> {
    return excelOrThrow().run(async (ctx) => {
      const sheet = ctx.workbook.worksheets.getItem(oldName);
      // @ts-ignore: isNullObject may not exist on SheetLike but runtime object has it
      if ((sheet as any).isNullObject) {
        throw new Error(`Worksheet "${oldName}" not found`);
      }
      // @ts-ignore: name property exists
      sheet.name = newName;
      await ctx.sync();
    });
  },
  async deleteWorksheet(name: string): Promise<void> {
    return excelOrThrow().run(async (ctx) => {
      const sheets = ctx.workbook.worksheets;
      sheets.load("items/name");
      await ctx.sync();
      const sheet = sheets.getItem(name);
      // @ts-ignore: isNullObject may not exist
      if ((sheet as any).isNullObject) {
        throw new Error(`Worksheet "${name}" not found`);
      }
      // @ts-ignore: delete method exists
      (sheet as any).delete();
      await ctx.sync();
    });
  },

  async getHyperlink(address: string): Promise<HyperlinkState | null> {
    return getHyperlink(address);
  },
  applyHyperlink,
  revertHyperlink,
  getComment,
  applyComment,
  revertComment,
  getMergeState,
  applyMerge,
  revertMerge,
  getAutoFilterState,
  applyAutoFilter,
  revertAutoFilter,
  getDataValidationState,
  applyDataValidation,
  revertDataValidation,
  getFreezePanes: getFreezeState,
  async setFreezePanes(frozenRows: number, frozenColumns: number): Promise<void> {
    await excelOrThrow().run(async (ctx) => {
      const sheet = ctx.workbook.worksheets.getActiveWorksheet();
      if (frozenRows === 0 && frozenColumns === 0) {
        sheet.freezePanes.unfreeze();
      } else {
        sheet.freezePanes.freezeAt(freezeAnchor(frozenRows, frozenColumns));
      }
      await ctx.sync();
    });
  },
};

/** What the user can put back if they change their mind. */
export interface AppliedWrite {
  address: string;
  /** Formulas as they were before we overwrote them. */
  priorFormulas: Array<Array<string | number | null>>;
}

/**
 * Apply a staged write, after the user accepted it.
 *
 * Values and formulas go through a single `formulas` assignment: Office treats
 * a plain literal in that array as a literal, and a leading "=" as a live
 * formula, so one array covers both without the two-assignment clobber.
 */
export async function applyWrite(write: PendingWrite): Promise<AppliedWrite> {
  return excelOrThrow().run(async (ctx) => {
    const { sheet, rangeAddress } = await resolveSheet(ctx, write.address);
    const height = write.values.length;
    const width = write.values[0]?.length ?? 0;
    const anchor = sheet.getRange(rangeAddress);
    anchor.load("rowIndex,columnIndex");
    await ctx.sync();

    const dest = sheet.getRangeByIndexes(anchor.rowIndex, anchor.columnIndex, height, width);
    dest.load("address,formulas");
    await ctx.sync();
    const priorFormulas = dest.formulas ?? [];

    dest.formulas = write.values.map((row) =>
      Array.from({ length: width }, (_, i) => {
        const v = row[i];
        return v === null || v === undefined ? "" : typeof v === "boolean" ? String(v) : v;
      }),
    );
    dest.format.autofitColumns();
    await ctx.sync();

    return { address: dest.address, priorFormulas };
  });
}

/** Restore the formulas captured before a write. */
export async function revertWrite(applied: AppliedWrite): Promise<void> {
  await excelOrThrow().run(async (ctx) => {
    const { sheet, rangeAddress } = await resolveSheet(ctx, applied.address);
    sheet.getRange(rangeAddress).formulas = applied.priorFormulas;
    await ctx.sync();
  });
}

/** Everything needed to put a cell note back. */
export interface AppliedNote {
  address: string;
  /** The note text before we overwrote it; null when the cell had none. */
  prior: string | null;
}

/**
 * Set a cell's note, after the user accepted the proposal. Assigning ""
 * removes a note, which is what undo does when there was none before.
 */
export async function applyNote(pending: PendingNote): Promise<AppliedNote> {
  return excelOrThrow().run(async (ctx) => {
    const { sheet, rangeAddress } = await resolveSheet(ctx, pending.address);
    const range = sheet.getRange(rangeAddress);
    range.load("address,comment");
    await ctx.sync();
    const prior = typeof range.comment === "string" && range.comment.trim() !== "" ? range.comment : null;
    range.comment = pending.text;
    await ctx.sync();
    return { address: range.address, prior };
  });
}

/** Put a cell note back the way it was. */
export async function revertNote(applied: AppliedNote): Promise<void> {
  await excelOrThrow().run(async (ctx) => {
    const { sheet, rangeAddress } = await resolveSheet(ctx, applied.address);
    sheet.getRange(rangeAddress).comment = applied.prior ?? "";
    await ctx.sync();
  });
}
// Re-exported so App.tsx can name the applied-merge type alongside its peers.
export type { AppliedMerge };
// Re-exported so App.tsx can name the applied-autofilter type alongside its peers.
export type { AppliedAutoFilter };
// Re-exported so App.tsx can name the applied-data-validation type alongside its peers.
export type { AppliedDataValidation };

/** Read whether a range currently sits inside one merged area. */
export async function getMergeState(address: string): Promise<MergeState> {
  return excelOrThrow().run(async (ctx) => {
    const { sheet, rangeAddress } = await resolveSheet(ctx, address);
    const range = sheet.getRange(rangeAddress);
    const mergedAreas = range.getMergedAreasOrNull?.() ?? null;
    if (mergedAreas) mergedAreas.load("areaCount");
    await ctx.sync();
    return { merged: !!mergedAreas && mergedAreas.areaCount > 0 };
  });
}

/**
 * Merge or unmerge a range, after the user accepted the proposal. merge()
 * combines the whole range into the top-left cell (Excel blanks the rest);
 * unmerge() splits a merged area back into individual cells.
 */
export async function applyMerge(pending: PendingMerge): Promise<AppliedMerge> {
  const previousState = await getMergeState(pending.address);
  await excelOrThrow().run(async (ctx) => {
    const { sheet, rangeAddress } = await resolveSheet(ctx, pending.address);
    const range = sheet.getRange(rangeAddress);
    if (pending.mode === "merge") {
      range.merge!(null);
    } else {
      range.unmerge!();
    }
    await ctx.sync();
  });
  return { address: pending.address, previousState };
}

/** Put a range's merge state back the way it was. */
export async function revertMerge(applied: AppliedMerge): Promise<void> {
  await excelOrThrow().run(async (ctx) => {
    const { sheet, rangeAddress } = await resolveSheet(ctx, applied.address);
    const range = sheet.getRange(rangeAddress);
    if (applied.previousState.merged) {
      range.merge!(null);
    } else {
      range.unmerge!();
    }
    await ctx.sync();
  });
}

/** Read whether the active worksheet's AutoFilter has any filter criteria set. */
export async function getAutoFilterState(): Promise<AutoFilterState> {
  return excelOrThrow().run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getActiveWorksheet();
    const af = sheet.autoFilter;
    af.load("criteria");
    await ctx.sync();
    const criteria = af.criteria ?? [];
    const applied = criteria.some((col) => Array.isArray(col) && col.some((c) => c != null));
    return { applied };
  });
}

/**
 * Apply or clear an AutoFilter, after the user accepted the proposal. apply()
 * puts filter dropdowns on the range's first row; clear() removes the
 * worksheet's AutoFilter entirely.
 */
export async function applyAutoFilter(pending: PendingAutoFilter): Promise<AppliedAutoFilter> {
  const previousState = await getAutoFilterState();
  await excelOrThrow().run(async (ctx) => {
    const { sheet, rangeAddress } = await resolveSheet(ctx, pending.address);
    if (pending.mode === "apply") {
      sheet.autoFilter.apply(sheet.getRange(rangeAddress));
    } else {
      sheet.autoFilter.clear();
    }
    await ctx.sync();
  });
  return { address: pending.address, previousState };
}

/** Restore the AutoFilter state captured before an apply/clear proposal was applied. */
export async function revertAutoFilter(applied: AppliedAutoFilter): Promise<void> {
  await excelOrThrow().run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getActiveWorksheet();
    if (applied.previousState.applied) {
      // The filter was on before; put dropdowns back on the proposal's range.
      const { rangeAddress } = await resolveSheet(ctx, applied.address);
      sheet.autoFilter.apply(sheet.getRange(rangeAddress));
    } else {
      sheet.autoFilter.clear();
    }
    await ctx.sync();
  });
}

/**
 * Read a range's current list (dropdown) data validation. Returns the choices
 * and whether blanks are allowed so an apply/clear proposal can be undone.
 */
export async function getDataValidationState(address: string): Promise<DataValidationState> {
  return excelOrThrow().run(async (ctx) => {
    const { sheet, rangeAddress } = await resolveSheet(ctx, address);
    const range = sheet.getRange(rangeAddress);
    const dv = range.dataValidation;
    if (!dv) return { hasList: false, items: [], allowBlank: false };
    dv.load("type,ignoreBlanks,rule");
    await ctx.sync();
    const source = dv.type === "List" && dv.rule?.list?.source ? dv.rule.list.source : "";
    const items = source
      .split(",")
      .map((s) => s.trim())
      .filter((s) => s !== "");
    return { hasList: items.length > 0, items, allowBlank: dv.ignoreBlanks === true };
  });
}

/**
 * Apply or clear a dropdown list (data validation) after the user accepted
 * the proposal. Uses the real Office.js Range.dataValidation channel.
 */
export async function applyDataValidation(pending: PendingDataValidation): Promise<AppliedDataValidation> {
  const previousState = await getDataValidationState(pending.address);
  await excelOrThrow().run(async (ctx) => {
    const { sheet, rangeAddress } = await resolveSheet(ctx, pending.address);
    const dv = sheet.getRange(rangeAddress).dataValidation;
    if (!dv) throw new Error("This Excel version does not expose range.dataValidation.");
    if (pending.mode === "list") {
      dv.rule = { list: { inCellDropDown: true, source: pending.items.join(",") } };
      dv.ignoreBlanks = pending.allowBlank;
    } else {
      dv.clear();
    }
    await ctx.sync();
  });
  return { address: pending.address, previousState };
}

/** Restore the data validation captured before an apply/clear proposal was applied. */
export async function revertDataValidation(applied: AppliedDataValidation): Promise<void> {
  await excelOrThrow().run(async (ctx) => {
    const { sheet, rangeAddress } = await resolveSheet(ctx, applied.address);
    const dv = sheet.getRange(rangeAddress).dataValidation;
    if (!dv) throw new Error("This Excel version does not expose range.dataValidation.");
    if (applied.previousState.hasList) {
      dv.rule = { list: { inCellDropDown: true, source: applied.previousState.items.join(",") } };
      dv.ignoreBlanks = applied.previousState.allowBlank;
    } else {
      dv.clear();
    }
    await ctx.sync();
  });
}
export interface AppliedHyperlink {
  address: string;
  /** The hyperlink state before we changed it. */
  previousState: HyperlinkState;
}
/** Read the current hyperlink state of a cell (null when it has none). */
export async function getHyperlink(address: string): Promise<HyperlinkState | null> {
  return excelOrThrow().run(async (ctx) => {
    const { sheet, rangeAddress } = await resolveSheet(ctx, address);
    const range = sheet.getRange(rangeAddress);
    range.load("hyperlink");
    await ctx.sync();
    const link = range.hyperlink;
    if (!link || !link.address) return null;
    return {
      url: link.address,
      text: link.textToDisplay ?? null,
    };
  });
}

/**
 * Set a cell's hyperlink, after the user accepted the proposal. Assigning a
 * { address, textToDisplay } object replaces any existing link; assigning null
 * removes it, which is what undo does when there was none before.
 */
export async function applyHyperlink(pending: PendingHyperlink): Promise<AppliedHyperlink> {
  return excelOrThrow().run(async (ctx) => {
    const { sheet, rangeAddress } = await resolveSheet(ctx, pending.address);
    const range = sheet.getRange(rangeAddress);
    range.load("hyperlink");
    await ctx.sync();
    const prior: HyperlinkState = range.hyperlink?.address
      ? { url: range.hyperlink.address, text: range.hyperlink.textToDisplay ?? null }
      : { url: null, text: null };
    if (pending.newState.url !== null) {
      range.hyperlink = {
        address: pending.newState.url,
        textToDisplay: pending.newState.text ?? pending.newState.url,
      };
    } else {
      range.hyperlink = null;
    }
    await ctx.sync();
    return { address: range.address, previousState: prior };
  });
}

/** Put a cell hyperlink back the way it was. */
export async function revertHyperlink(applied: AppliedHyperlink): Promise<void> {
  await excelOrThrow().run(async (ctx) => {
    const { sheet, rangeAddress } = await resolveSheet(ctx, applied.address);
    const range = sheet.getRange(rangeAddress);
    if (applied.previousState.url !== null) {
      range.hyperlink = {
        address: applied.previousState.url,
        textToDisplay: applied.previousState.text ?? applied.previousState.url,
      };
    } else {
      range.hyperlink = null;
    }
    await ctx.sync();
  });
}

/**
 * The comments anchored to a single cell. A cell can host more than one
 * threaded comment in the API's eyes; we only ever manage one, so anything
 * beyond the first is refused rather than silently clobbered.
 */
async function cellComments(
  ctx: ContextLike,
  address: string,
): Promise<{ rangeAddress: string; comments: CommentCollectionLike; first: CommentLike | null }> {
  const { sheet, rangeAddress } = await resolveSheet(ctx, address);
  const range = sheet.getRange(rangeAddress);
  const comments = range.comments;
  if (!comments) throw new Error("This host does not expose cell comments.");
  comments.load("items/content");
  await ctx.sync();
  return { rangeAddress, comments, first: comments.items[0] ?? null };
}

/** Read the current threaded comment on a cell (null when it has none). */
export async function getComment(address: string): Promise<CommentState | null> {
  return excelOrThrow().run(async (ctx) => {
    const { comments, first } = await cellComments(ctx, address);
    if (comments.items.length > 1) {
      throw new Error("That cell has more than one threaded comment; this tool only manages one.");
    }
    if (!first) return null;
    const text = typeof first.content === "string" ? first.content : "";
    return { text: text.trim() !== "" ? text : null };
  });
}

/**
 * Add, replace or delete a cell's threaded comment, after the user accepted
 * the proposal. Replacing assigns the comment's content; undo restores the
 * captured text or deletes a comment that did not exist before.
 */
export async function applyComment(pending: PendingComment): Promise<AppliedComment> {
  return excelOrThrow().run(async (ctx) => {
    const { comments, first } = await cellComments(ctx, pending.address);
    if (comments.items.length > 1) {
      throw new Error("That cell has more than one threaded comment; this tool only manages one.");
    }
    const prior: CommentState =
      first && typeof first.content === "string" && first.content.trim() !== ""
        ? { text: first.content }
        : { text: null };
    if (pending.newState.text !== null) {
      if (first) first.content = pending.newState.text;
      else comments.add(pending.newState.text);
    } else {
      first?.delete();
    }
    await ctx.sync();
    return { address: pending.address, previousState: prior };
  });
}

/** Put a cell's threaded comment back the way it was. */
export async function revertComment(applied: AppliedComment): Promise<void> {
  await excelOrThrow().run(async (ctx) => {
    const { comments, first } = await cellComments(ctx, applied.address);
    if (comments.items.length > 1) {
      throw new Error("That cell has more than one threaded comment; this tool only manages one.");
    }
    if (applied.previousState.text !== null) {
      if (first) first.content = applied.previousState.text;
      else comments.add(applied.previousState.text);
    } else {
      first?.delete();
    }
    await ctx.sync();
  });
}

/** Everything needed to put a freeze/unfreeze panes proposal back. */
export interface AppliedFreezePanes {
  address: string;
  /** The freeze state before we changed it. */
  previousState: FreezeState;
}

/** Zero-based column index -> spreadsheet letters (0 -> A, 26 -> AA). */
function colLetter(index: number): string {
  let n = index;
  let out = "";
  do {
    out = String.fromCharCode(65 + (n % 26)) + out;
    n = Math.floor(n / 26) - 1;
  } while (n >= 0);
  return out;
}

/** The cell whose top-left pane boundary matches frozenRows/frozenColumns ("B2" for 1/1). */
function freezeAnchor(rows: number, columns: number): string {
  return `${colLetter(columns)}${rows + 1}`;
}

/** Read the active worksheet's current freeze state. */
export async function getFreezeState(): Promise<FreezeState> {
  return excelOrThrow().run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getActiveWorksheet();
    const loc = sheet.freezePanes.getLocationOrNullObject();
    loc.load("address,isNullObject");
    await ctx.sync();
    if (loc.isNullObject || loc.address === "") {
      return { frozen: false, frozenRows: 0, frozenColumns: 0 };
    }
    const m = /^([A-Z]+)(\d+)/.exec(loc.address.replace(/^[^!]*!/, ""));
    return {
      frozen: true,
      frozenRows: m ? parseInt(m[2]!, 10) - 1 : 0,
      frozenColumns: m ? columnIndexOf(m[1]!) : 0,
    };
  });
}

/** Reverse of colLetter: "A" -> 0, "AA" -> 26. */
function columnIndexOf(letters: string): number {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

/** Apply a staged freeze/unfreeze panes proposal, after the user accepted it. */
export async function applyFreezePanes(pending: PendingFreezePanes): Promise<AppliedFreezePanes> {
  return excelOrThrow().run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getActiveWorksheet();
    const { frozenRows, frozenColumns } = pending.newState;
    if (frozenRows === 0 && frozenColumns === 0) {
      sheet.freezePanes.unfreeze();
    } else {
      sheet.freezePanes.freezeAt(freezeAnchor(frozenRows, frozenColumns));
    }
    await ctx.sync();
    return { address: pending.address, previousState: pending.previousState };
  });
}

/** Restore the freeze state captured before a freeze/unfreeze proposal was applied. */
export async function revertFreezePanes(applied: AppliedFreezePanes): Promise<void> {
  await excelOrThrow().run(async (ctx) => {
    const sheet = ctx.workbook.worksheets.getActiveWorksheet();
    const { frozenRows, frozenColumns } = applied.previousState;
    if (!applied.previousState.frozen || (frozenRows === 0 && frozenColumns === 0)) {
      sheet.freezePanes.unfreeze();
    } else {
      sheet.freezePanes.freezeAt(freezeAnchor(frozenRows, frozenColumns));
    }
    await ctx.sync();
  });
}

/** Everything needed to put a range's formatting back. */
export interface AppliedFormat {
  address: string;
  prior: { fill: string | null; fontColor: string | null; bold: boolean | null; italic: boolean | null; numberFormat: string[][] | null };
  /** Ids of conditional formats this apply added, so undo can delete exactly those. */
  addedConditionalIds: string[];
}

/** Map a ConditionalSpec to Office.js conditionalFormats.add arguments. */
function conditionalAddArgs(when: ConditionalSpec["when"]): unknown[] {
  switch (when) {
    case "positive":
      return ["CellIs", null, "GreaterThan", "0"];
    case "negative":
      return ["CellIs", null, "LessThan", "0"];
    case "blank":
      return ["CellIs", null, "EqualTo", "="];
    case "top10":
      return ["TopBottom", null, null, null]; // rank defaults to top 10
  }
}

/**
 * Apply a staged formatting proposal, after the user accepted it. Only the
 * properties present on the spec are touched; the rest keep whatever the user
 * had. Conditional rules are added as real Excel conditional formats, so they
 * keep tracking the data.
 */
export async function applyFormat(pending: PendingFormat): Promise<AppliedFormat> {
  return excelOrThrow().run(async (ctx) => {
    const { sheet, rangeAddress } = await resolveSheet(ctx, pending.address);
    const range = sheet.getRange(rangeAddress);
    range.load("address,format/fill/color,format/font/color,format/font/bold,format/font/italic,format/numberFormat");
    await ctx.sync();

    const format = range.format;
    const prior = {
      fill: format.fill.color ?? null,
      fontColor: format.font.color ?? null,
      bold: format.font.bold ?? null,
      italic: format.font.italic ?? null,
      numberFormat: format.numberFormat ?? null,
    };

    const { format: spec, conditional } = pending;
    if (spec.fill !== undefined) format.fill.color = spec.fill;
    if (spec.fontColor !== undefined) format.font.color = spec.fontColor;
    if (spec.bold !== undefined) format.font.bold = spec.bold;
    if (spec.italic !== undefined) format.font.italic = spec.italic;
    if (spec.numberFormat !== undefined) {
      range.load("rowCount,columnCount");
      await ctx.sync();
      const nf: string[][] = [];
      for (let r = 0; r < range.rowCount; r++) nf.push(Array(range.columnCount).fill(spec.numberFormat));
      format.numberFormat = nf;
    }

    const addedConditionalIds: string[] = [];
    if (conditional) {
      const style = conditional.style;
      const args = conditionalAddArgs(conditional.when);
      const added = range.conditionalFormats.add(...args) as ConditionalFormatLike & {
        format: { fill: { color: string }; font: { color: string; bold: boolean } };
      };
      added.format.fill.color = style.fill ?? "";
      added.format.font.color = style.fontColor ?? "";
      if (style.bold !== undefined) added.format.font.bold = style.bold;
      await ctx.sync();
      addedConditionalIds.push(added.id);
    }

    await ctx.sync();
    return { address: range.address, prior, addedConditionalIds };
  });
}

/** Undo an accepted format, restoring the captured prior state. */
export async function revertFormat(applied: AppliedFormat): Promise<void> {
  await excelOrThrow().run(async (ctx) => {
    const { sheet, rangeAddress } = await resolveSheet(ctx, applied.address);
    const range = sheet.getRange(rangeAddress);
    const { prior, addedConditionalIds } = applied;
    for (const id of addedConditionalIds) {
      range.conditionalFormats.getItem(id).delete();
    }
    if (prior.fill !== null) range.format.fill.color = prior.fill;
    if (prior.fontColor !== null) range.format.font.color = prior.fontColor;
    if (prior.bold !== null) range.format.font.bold = prior.bold;
    if (prior.italic !== null) range.format.font.italic = prior.italic;
    if (prior.numberFormat !== null) range.format.numberFormat = prior.numberFormat;
    await ctx.sync();
  });
}

/** Our generic chart kinds -> Office.js chart-type strings. */
const CHART_TYPE_NAMES: Record<ChartKind, string> = {
  column: "ColumnClustered",
  bar: "BarClustered",
  line: "Line",
  pie: "Pie",
};

/**
 * Insert a chart over a range, after the user accepted the proposal.
 * Sheet-qualified addresses chart data on the named sheet, like reads do.
 */
export async function applyChart(chart: PendingChart): Promise<{ address: string }> {
  return excelOrThrow().run(async (ctx) => {
    const { sheet, rangeAddress } = await resolveSheet(ctx, chart.address);
    const added = sheet.charts.add(CHART_TYPE_NAMES[chart.chartType], sheet.getRange(rangeAddress));
    if (chart.title) added.title.text = chart.title;
    await ctx.sync();
    return { address: chart.address };
  });
}
