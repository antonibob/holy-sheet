/**
 * General-purpose Excel bench scenarios. Nothing reconciliation-specific: each
 * task is the kind of thing any spreadsheet assistant should handle — live
 * formulas, aggregation, sorting, derived columns. The providerScript is what
 * a competent model would plausibly do; the scorer checks the sheet outcome.
 */
import type { BenchTask, ProviderTurn } from "./types.js";
import { expectAllToolsOk, expectCell, expectFormula, expectGrid, expectStagedWrite } from "./score.js";

const ctxCall = (): ProviderTurn => [{ name: "get_sheet_context", args: {} }];

/** Monthly sales fixture used by the formula scenarios. */
const sales = {
  name: "Sales",
  rows: [
    ["Month", "Revenue"],
    ["Jan", 1200],
    ["Feb", 1550],
    ["Mar", 980],
    ["Apr", 1725],
    ["May", 1105],
    ["Jun", 1640],
  ],
};

const revenueSum = 1200 + 1550 + 980 + 1725 + 1105 + 1640; // 8200
const revenueAvg = revenueSum / 6;

export const TASKS: BenchTask[] = [
  {
    id: "sum-column-total-row",
    instruction: "Add a Total row under the revenue column with a live SUM formula.",
    fixture: sales,
    providerScript: [
      ctxCall(),
      [{ name: "propose_write", args: { address: "A8:B8", note: "Total row", values: [["Total", "=SUM(B2:B7)"]] } }],
      [],
    ],
    score: [expectAllToolsOk(), expectStagedWrite(), expectFormula("B8", "SUM(B2:B7)"), expectCell("B8", revenueSum)],
  },
  {
    id: "average-formula",
    instruction: "Put the average monthly revenue in D2 using a live formula.",
    fixture: sales,
    providerScript: [
      ctxCall(),
      [{ name: "propose_write", args: { address: "D2", note: "Average revenue", values: [["=AVERAGE(B2:B7)"]] } }],
      [],
    ],
    score: [expectAllToolsOk(), expectFormula("D2", "AVERAGE"), expectCell("D2", revenueAvg)],
  },
  {
    id: "group-by-aggregation",
    instruction: "Sum the Amount by Region and write a small summary table starting at E1.",
    fixture: {
      name: "Orders",
      rows: [
        ["Region", "Amount"],
        ["East", 100],
        ["West", 250],
        ["East", 150],
        ["West", 75],
        ["North", 300],
        ["East", 50],
      ],
    },
    providerScript: [
      ctxCall(),
      [{ name: "aggregate_range", args: { address: "A1:B7", groupBy: 0, valueColumn: 1 } }],
      [
        {
          name: "propose_write",
          args: {
            address: "D1:E4",
            note: "Totals by region",
            values: [
              ["Region", "Total"],
              ["East", "=SUM(B2,B4,B7)"],
              ["West", "=SUM(B3,B5)"],
              ["North", 300],
            ],
          },
        },
      ],
      [],
    ],
    // East 100+150+50=300, West 250+75=325.
    score: [
      expectAllToolsOk(),
      expectStagedWrite(),
      expectCell("E2", 300),
      expectCell("E3", 325),
      expectCell("E4", 300),
    ],
  },
  {
    id: "sort-descending",
    instruction: "Sort the data rows by Score from highest to lowest, keeping the header in place.",
    fixture: {
      name: "Scores",
      rows: [
        ["Name", "Score"],
        ["ana", 72],
        ["bil", 91],
        ["cyd", 58],
        ["dee", 84],
      ],
    },
    providerScript: [
      ctxCall(),
      [{ name: "read_range", args: { address: "A1:B5" } }],
      [
        {
          name: "propose_write",
          args: {
            address: "A2:B5",
            note: "Sorted by Score descending",
            values: [
              ["bil", 91],
              ["dee", 84],
              ["ana", 72],
              ["cyd", 58],
            ],
          },
        },
      ],
      [],
    ],
    score: [
      expectAllToolsOk(),
      expectStagedWrite(),
      expectGrid([
        ["Name", "Score"],
        ["bil", 91],
        ["dee", 84],
        ["ana", 72],
        ["cyd", 58],
      ]),
    ],
  },
  {
    id: "percent-of-total-column",
    instruction: "Add a Share % column showing each month's revenue as a percent of the total.",
    fixture: sales,
    providerScript: [
      ctxCall(),
      [
        {
          name: "propose_write",
          args: {
            address: "C1:C7",
            note: "Share of total",
            values: [
              ["Share %"],
              ["=B2/B8"],
              ["=B3/B8"],
              ["=B4/B8"],
              ["=B5/B8"],
              ["=B6/B8"],
              ["=B7/B8"],
            ],
          },
        },
      ],
      [{ name: "propose_write", args: { address: "A8:B8", note: "Total", values: [["Total", "=SUM(B2:B7)"]] } }],
      [],
    ],
    score: [
      expectAllToolsOk(),
      expectStagedWrite(),
      expectFormula("C2", "B2/B8"),
      expectCell("C2", 1200 / revenueSum),
      expectCell("C5", 1725 / revenueSum),
    ],
  },
  {
    id: "derived-column-arithmetic",
    instruction: "Add a Revenue column that multiplies Units by Price for every row.",
    fixture: {
      name: "Orders",
      rows: [
        ["Item", "Units", "Price"],
        ["pen", 10, 2],
        ["pad", 4, 15],
        ["ink", 7, 9],
      ],
    },
    providerScript: [
      ctxCall(),
      [
        {
          name: "propose_write",
          args: {
            address: "D1:D4",
            note: "Revenue",
            values: [["Revenue"], ["=B2*C2"], ["=B3*C3"], ["=B4*C4"]],
          },
        },
      ],
      [],
    ],
    score: [expectAllToolsOk(), expectCell("D2", 20), expectCell("D3", 60), expectCell("D4", 63)],
  },
];
