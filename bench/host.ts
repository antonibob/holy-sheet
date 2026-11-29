/**
 * An in-memory Host for the benchmark harness: a plain grid that answers the
 * same questions Excel would. Staged writes are "approved" immediately, so
 * scorers see the sheet the way a user would after clicking Accept.
 */
import type {
  CellValue,
  FormulaReadResult,
  Host,
  PendingWrite,
  RawSheetContext,
  ReadResult,
} from "../src/office/executor.js";
import type { BenchHost, SheetFixture } from "./types.js";

/** Zero-based [row, col] for the leading cell of an A1-style address. */
export function anchorOf(address: string): [number, number] {
  const cell = address.includes("!") ? address.slice(address.indexOf("!") + 1) : address;
  const m = /^\$?([A-Z]+)\$?(\d+)/i.exec(cell.trim());
  if (!m) return [0, 0];
  const col = m[1]!
    .toUpperCase()
    .split("")
    .reduce((acc, ch) => acc * 26 + (ch.charCodeAt(0) - 64), 0) - 1;
  return [Number(m[2]) - 1, col];
}

function parseRange(address: string): { r0: number; c0: number; r1: number; c1: number } {
  const parts = address.split(":");
  const [r0, c0] = anchorOf(parts[0] ?? "A1");
  const [r1, c1] = parts[1] ? anchorOf(parts[1]) : [r0, c0];
  return { r0, c0, r1, c1 };
}

export function makeGridHost(fixture: SheetFixture): BenchHost {
  // Pad every row to a common width so writes can never create ragged grids.
  const width = Math.max(0, ...fixture.rows.map((r) => r.length));
  const grid: CellValue[][] = fixture.rows.map((r) => {
    const row = r.slice();
    while (row.length < width) row.push(null);
    return row;
  });
  const writes: PendingWrite[] = [];
  const tables: string[] = [];

  const host: Host = {
    async getSheetContext(sampleRows: number): Promise<RawSheetContext> {
      return {
        sheetName: fixture.name,
        usedRangeAddress: `A1:${columnLetter(Math.max(0, width - 1))}${grid.length}`,
        rowCount: grid.length,
        columnCount: width,
        selectionAddress: "A1",
        sample: grid.slice(0, sampleRows),
        sampleFormulas: grid.slice(0, sampleRows).map((row) => row.map((v) => String(v ?? ""))),
        tables: tables.map((address) => ({ address, name: `Table${tables.indexOf(address) + 1}` })),
      };
    },
    async getSheetNames() {
      return [fixture.name];
    },
    async readRange(address: string, maxRows: number): Promise<ReadResult> {
      const { r0, c0, r1, c1 } = parseRange(address);
      const values: CellValue[][] = [];
      for (let r = r0; r <= r1 && values.length < maxRows; r++) {
        const row: CellValue[] = [];
        for (let c = c0; c <= c1; c++) row.push(grid[r]?.[c] ?? null);
        values.push(row);
      }
      const totalRows = r1 - r0 + 1;
      return { address, values, truncated: totalRows > values.length, totalRows };
    },
    async readFormulas(address: string, maxRows: number): Promise<FormulaReadResult> {
      const view = await host.readRange(address, maxRows);
      return {
        address: view.address,
        formulas: view.values.map((row) => row.map((v) => String(v ?? ""))),
        truncated: view.truncated,
        totalRows: view.totalRows,
      };
    },
    async createTable(address: string) {
      tables.push(address);
      return { address };
    },
  };

  function applyWrite(write: PendingWrite): void {
    writes.push(write);
    const [r0, c0] = anchorOf(write.address);
    write.values.forEach((row, dr) => {
      const gridRow = grid[r0 + dr] ?? (grid[r0 + dr] = []);
      row.forEach((v, dc) => {
        gridRow[c0 + dc] = v;
      });
    });
  }

  return { host, grid, tables, writes, applyWrite };
}

export function columnLetter(index: number): string {
  let n = index;
  let out = "";
  do {
    out = String.fromCharCode(65 + (n % 26)) + out;
    n = Math.floor(n / 26) - 1;
  } while (n >= 0);
  return out;
}

export type { PendingWrite };
