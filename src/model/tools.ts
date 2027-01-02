/**
 * Tool definitions handed to the model.
 *
 * This replaces the keyword routing that used to live in the taskpane. The app
 * no longer guesses intent from the user's wording — the model is shown what it
 * can do and picks, with arguments it chose from real sheet context.
 *
 * Shape is the OpenAI function-calling schema, which OpenRouter accepts
 * verbatim on /api/v1/chat/completions.
 */

export interface ToolSchema {
  type: "function";
  function: {
    name: string;
    description: string;
    parameters: {
      type: "object";
      properties: Record<string, unknown>;
      required?: string[];
      additionalProperties?: false;
    };
  };
}

/** A tool call the model asked for, after arguments are parsed. */
export interface ToolCall {
  id: string;
  name: string;
  args: Record<string, unknown>;
  /** Set when the model emitted arguments we could not parse as JSON. */
  parseError?: string;
}

/** The result of executing one tool call, fed back to the model. */
export interface ToolResult {
  toolCallId: string;
  name: string;
  /** JSON-serialisable payload the model reads. */
  content: unknown;
  isError?: boolean;
}

const A1 = "An A1-style range address, e.g. \"B2:D400\" or \"Sheet2!A1:C99\".";

export const TOOLS: ToolSchema[] = [
  {
    type: "function",
    function: {
      name: "list_sheets",
      description:
        "List the names of every worksheet in the workbook. Use this before addressing a range on a non-active sheet, so you quote the sheet name exactly.",
      parameters: { type: "object", properties: {}, additionalProperties: false },
    },
  },
  {
    type: "function",
    function: {
      name: "get_sheet_context",
      description:
        "Inspect the active worksheet before doing anything else. Returns the sheet name, the used-range address and size, the detected header row with column letters and inferred types, any named Excel tables, and a small sample of data rows. Call this first whenever you need to know what columns exist or where the data sits. Cheap — prefer it over guessing.",
      parameters: { type: "object", properties: {}, additionalProperties: false },
    },
  },
  {
    type: "function",
    function: {
      name: "read_range",
      description:
        "Read the cell values of a specific range. Use after get_sheet_context when you need actual data rather than a sample. Large ranges are truncated; the reply says so when that happens.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: A1 },
          maxRows: {
            type: "integer",
            description: "Cap on rows returned. Defaults to 200. Raise only when you genuinely need more.",
          },
        },
        required: ["address"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "read_formulas",
      description:
        "Read the FORMULA view of a range instead of its computed values. Each cell comes back as its formula string (e.g. \"=SUM(B2:B9)\") or, for constants, its literal value. Use this to see how a sheet is computed, to check whether a number is live or pasted, and before proposing writes that reference existing formulas.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: A1 },
          maxRows: {
            type: "integer",
            description: "Cap on rows returned. Defaults to 200. Raise only when you genuinely need more.",
          },
        },
        required: ["address"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "read_notes",
      description:
        "Read the cell notes/comments in a range as plain text with each note's cell address. Use this to surface annotations the user or colleagues left on the data. A range with no notes returns an empty list — that is normal, not an error.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: A1 },
        },
        required: ["address"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "propose_note",
      description:
        "Stage a cell note (comment) on ONE cell for the user to review. This does NOT modify the sheet — the user accepts or rejects the proposal. Adding a note where one exists replaces its text; the old text is kept for undo.",
      parameters: {
        type: "object",
        properties: {
          address: {
            type: "string",
            description: "A single cell, e.g. \"B2\" or \"Sheet2!B2\". Ranges are rejected.",
          },
          text: { type: "string", description: "The note's plain text." },
        },
        required: ["address", "text"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "reconcile_columns",
      description:
        "Run the deterministic reconciliation engine over two amount columns (for example GL/book against bank). Returns exact integer-cent totals, one-to-one matched pairs with their real worksheet row numbers, unmatched rows on each side, the residual, and a transposition check. YOU MUST NOT do this arithmetic yourself — call this tool and report what it returns. Amounts are parsed from messy exports (parentheses negatives, DR/CR markers, currency symbols, European decimals).",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: A1 + " Must cover both columns." },
          columnA: {
            type: "integer",
            description: "Zero-based column index WITHIN the address for the first (book/GL) amounts.",
          },
          columnB: {
            type: "integer",
            description: "Zero-based column index WITHIN the address for the second (bank) amounts.",
          },
          toleranceCents: {
            type: "integer",
            description: "Allowed per-pair difference in cents. Defaults to 0 (exact). Use sparingly.",
          },
        },
        required: ["address", "columnA", "columnB"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "find_duplicates",
      description:
        "Flag likely duplicate payments: same vendor and same amount within a date window. Deterministic — call this instead of eyeballing rows.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: A1 },
          vendorColumn: { type: "integer", description: "Zero-based column index within the address." },
          amountColumn: { type: "integer", description: "Zero-based column index within the address." },
          dateColumn: { type: "integer", description: "Zero-based column index within the address." },
          dateWindowDays: { type: "integer", description: "Defaults to 3." },
        },
        required: ["address", "vendorColumn", "amountColumn", "dateColumn"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "aggregate_range",
      description:
        "Compute a group-by summary HOST-SIDE: group rows by one column and sum/count/min/max/avg an amount column. Returns exact integer-cent totals per group plus a grand total, without any row data entering the conversation. Use this instead of read_range whenever the question is 'how much per X' or 'total for Y' — never add rows up yourself, and never pull thousands of rows into context to sum them. Pick the column indices from get_sheet_context's columnDetail.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: A1 + " Should include the header row; the first row is treated as the header." },
          groupBy: { type: "integer", description: "Zero-based column index within the address to group by (e.g. Category)." },
          valueColumn: { type: "integer", description: "Zero-based column index within the address of the amount column to aggregate." },
        },
        required: ["address", "groupBy", "valueColumn"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "propose_write",
      description:
        "Stage a change to the worksheet for the user to review. This does NOT modify the sheet — it shows the user a before/after diff which they accept or reject. This is the ONLY way to put anything into a cell. Never claim you have written something; say you have proposed it. Values beginning with = are written as live formulas.",
      parameters: {
        type: "object",
        properties: {
          address: {
            type: "string",
            description: A1 + " Must match the shape of `values` exactly.",
          },
          values: {
            type: "array",
            description: "Rows of cell values. Every row must have the same length.",
            items: {
              type: "array",
              items: { type: ["string", "number", "null"] },
            },
          },
          note: {
            type: "string",
            description: "One short line telling the user what this change does, shown above the diff.",
          },
        },
        required: ["address", "values", "note"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "sort_range",
      description:
        "Stage a sort of a range's rows by one column, for the user to approve. This does NOT modify the sheet — it shows a before/after diff the user accepts or rejects. The first row of the address is treated as a header and stays put; every data row stays intact. Rows are compared numerically when both cells are numeric, otherwise as text; blanks sink to the bottom.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: A1 },
          column: {
            type: "integer",
            description: "Zero-based column offset within the address to sort by (0 = the range's first column).",
          },
          direction: {
            type: "string",
            enum: ["asc", "desc"],
            description: "Sort direction. Defaults to asc.",
          },
          note: {
            type: "string",
            description: "One short line telling the user what this sort does, shown above the diff.",
          },
        },
        required: ["address", "column"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "propose_replace",
      description:
        "Stage a find-and-replace over a range for the user to approve. This does NOT modify the sheet — it shows a before/after diff the user accepts or rejects. Returns the number of cells that would change.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: A1 },
          findText: { type: "string", description: "Text to search for." },
          replaceText: { type: "string", description: "Text to replace matches with." },
          matchCase: {
            type: "boolean",
            description: "If true, match is case-sensitive; otherwise case-insensitive. Defaults to false.",
          },
          matchEntireCell: {
            type: "boolean",
            description: "If true, the entire cell contents must match findText to be replaced. Defaults to false.",
          },
          note: {
            type: "string",
            description: "One short line telling the user what this change does, shown above the diff.",
          },
        },
        required: ["address", "findText", "replaceText"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "propose_clear_range",
      description:
        "Stage clearing the CONTENTS of a range (values and formulas become empty) for the user to approve. This does NOT modify the sheet — it shows a before/after diff the user accepts or rejects. Formatting, notes and structure are untouched; only what is typed in the cells is cleared.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: A1 },
          note: {
            type: "string",
            description: "One short line telling the user what this change does, shown above the diff.",
          },
        },
        required: ["address"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "propose_freeze_panes",
      description:
        "Stage freezing (or unfreezing) the panes of a worksheet for the user to approve. This does NOT modify the sheet — it shows a proposal the user accepts or rejects. Freezing at a cell locks everything above and to the left of it (e.g. freezing at B2 locks row 1 and column A). Use it when the user wants headers to stay visible while scrolling.",
      parameters: {
        type: "object",
        properties: {
          address: {
            type: "string",
            description:
              'The top-left cell of the scrollable area, e.g. "B2" to freeze row 1 and column A. Required unless unfreeze is true.',
          },
          unfreeze: {
            type: "boolean",
            description: "Set true to remove all frozen panes instead of freezing at an address.",
          },
          note: {
            type: "string",
            description: "One short line telling the user what this change does, shown above the proposal.",
          },
        },
        required: ["address"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "propose_insert_rows",
      description:
        "Stage an insertion of blank rows inside a range for the user to approve. This does NOT modify the sheet — it shows a before/after diff the user accepts or rejects. The blank rows push the rows below down (values shift, nothing is overwritten).",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: A1 },
          atRow: {
            type: "integer",
            description: "Zero-based row offset within the address where the new blank rows go (0 = at the very top of the range).",
          },
          count: {
            type: "integer",
            description: "How many blank rows to insert. Defaults to 1; maximum 1000.",
          },
          note: {
            type: "string",
            description: "One short line telling the user what this change does, shown above the diff.",
          },
        },
        required: ["address", "atRow"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "propose_delete_rows",
      description:
        "Stage a deletion of consecutive rows of a range for the user to approve. This does NOT modify the sheet — it shows a before/after diff the user accepts or rejects. Rows below shift up; the range's first (header) row can never be deleted. Deleting many rows is one proposal, not one per row.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: A1 },
          fromRow: {
            type: "integer",
            description: "Zero-based row offset within the address of the first row to delete (1 = the first data row below the header).",
          },
          toRow: {
            type: "integer",
            description: "Zero-based row offset of the LAST row to delete, inclusive. Same as fromRow for a single row.",
          },
          note: {
            type: "string",
            description: "One short line telling the user what this change does, shown above the diff.",
          },
        },
        required: ["address", "fromRow", "toRow"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "propose_insert_columns",
      description:
        "Stage an insertion of blank columns inside a range for the user to approve. This does NOT modify the sheet — it shows a before/after diff the user accepts or rejects. The blank columns push the columns to the right (values shift, nothing is overwritten).",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: A1 },
          atColumn: {
            type: "integer",
            description: "Zero-based column offset within the address where the new blank columns go (0 = at the very left of the range).",
          },
          count: {
            type: "integer",
            description: "How many blank columns to insert. Defaults to 1; maximum 500.",
          },
          note: {
            type: "string",
            description: "One short line telling the user what this change does, shown above the diff.",
          },
        },
        required: ["address", "atColumn"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "propose_delete_columns",
      description:
        "Stage a deletion of consecutive columns of a range for the user to approve. This does NOT modify the sheet — it shows a before/after diff the user accepts or rejects. Columns to the right shift left; all columns in the range are eligible for deletion, but deleting all columns of the range is not allowed. Deleting many columns is one proposal, not one per column.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: A1 },
          fromColumn: {
            type: "integer",
            description: "Zero-based column offset within the address of the first column to delete.",
          },
          toColumn: {
            type: "integer",
            description: "Zero-based column offset of the LAST column to delete, inclusive. Same as fromColumn for a single column.",
          },
          note: {
            type: "string",
            description: "One short line telling the user what this change does, shown above the diff.",
          },
        },
        required: ["address", "fromColumn", "toColumn"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "propose_chart",
      description: "Stage a chart proposal for the user to review. This does NOT modify the sheet — it shows the user a proposed chart which they accept or reject. This is the ONLY way to put a chart into a sheet. Never claim you have inserted a chart; say you have proposed it.",
      parameters: {
        type: "object",
        properties: {
          address: {
            type: "string",
            description: A1 + " Must be a single contiguous range containing the data to chart.",
          },
          chartType: {
            type: "string",
            description: "Type of chart to propose: column, bar, line, or pie.",
            enum: ["column", "bar", "line", "pie"],
          },
          title: {
            type: "string",
            description: "Optional chart title. If omitted, no title is set.",
          },
        },
        required: ["address", "chartType"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "create_table",
      description: "Convert a range into a native Excel Table. Ask the user first unless they clearly requested it.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: A1 },
          hasHeaders: { type: "boolean", description: "Whether the first row holds column names. Defaults to true." },
        },
        required: ["address"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "propose_format",
      description:
        "Stage FORMATTING for the user to review — this does NOT modify the sheet. Supports static formatting over a range (fill colour, font colour, bold, italic, number format such as \"#,##0.00\") and one rule-driven conditional format (e.g. shade negative amounts red, highlight blanks, bold the top 10 values). Say you have proposed the formatting; never claim it is applied.",
      parameters: {
        type: "object",
        properties: {
          address: { type: "string", description: A1 },
          format: {
            type: "object",
            description: "Static formatting applied to every cell in the address. Omitted properties are left untouched.",
            properties: {
              fill: { type: "string", description: "Background colour as hex, e.g. \"#FFF3CD\"." },
              fontColor: { type: "string", description: "Font colour as hex, e.g. \"#B00020\"." },
              bold: { type: "boolean" },
              italic: { type: "boolean" },
              numberFormat: { type: "string", description: "Excel number format code, e.g. \"#,##0.00\" or \"0.0%\"." },
            },
            additionalProperties: false,
          },
          conditional: {
            type: "object",
            description: "Optional rule-driven format evaluated by Excel over the address.",
            properties: {
              when: {
                type: "string",
                enum: ["positive", "negative", "blank", "top10"],
                description: "Which cells match: positive/negative numbers, blank cells, or the top 10 values.",
              },
              style: {
                type: "object",
                properties: {
                  fill: { type: "string", description: "Background colour as hex." },
                  fontColor: { type: "string", description: "Font colour as hex." },
                  bold: { type: "boolean" },
                },
                additionalProperties: false,
              },
            },
            required: ["when", "style"],
            additionalProperties: false,
          },
          note: {
            type: "string",
            description: "One short line telling the user what this formatting does, shown above the preview.",
          },
        },
        required: ["address", "format", "note"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "manage_sheets",
      description: "Manage worksheets: create a new empty sheet, rename an existing sheet, or delete a sheet. Create is immediate; rename and delete are staged proposals the user must approve.",
      parameters: {
        type: "object",
        properties: {
          action: {
            type: "string",
            enum: ["create", "rename", "delete"],
            description: "What to do with the sheet.",
          },
          name: {
            type: "string",
            description: "The sheet name to act upon. For create, this is the new sheet name.",
          },
          newName: {
            type: "string",
            description: "For rename, the new sheet name.",
          },
        },
        required: ["action", "name"],
        additionalProperties: false,
      },
    }
  },
  {
    type: "function",
    function: {
      name: "propose_comment",
      description: "Stage adding or deleting a threaded cell comment on ONE cell for the user to review. This does NOT modify the sheet — the user accepts or rejects the proposal. Adding a comment where one exists replaces its text; the old text is kept for undo.",
      parameters: {
        type: "object",
        properties: {
          address: {
            type: "string",
            description: "A single cell, e.g. \"B2\" or \"Sheet2!B2\". Ranges are rejected.",
          },
          text: {
            type: "string",
            description: "The comment's plain text. Required unless remove is true.",
          },
          remove: {
            type: "boolean",
            description: "Set true to delete the cell's existing comment.",
          },
          note: {
            type: "string",
            description: "One short line telling the user what this change does, shown above the proposal.",
          },
        },
        required: ["address"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "propose_hyperlink",
      description: "Stage setting or removing a hyperlink on ONE cell for the user to review. This does NOT modify the sheet — the user accepts or rejects the proposal. Setting a hyperlink where one exists replaces it; the previous hyperlink is kept for undo. Removing a hyperlink deletes it.",
      parameters: {
        type: "object",
        properties: {
          address: {
            type: "string",
            description: "A single cell, e.g. \"B2\" or \"Sheet2!B2\". Ranges are rejected.",
          },
          url: {
            type: "string",
            description: "The URL to set. Required unless remove is true.",
          },
          text: {
            type: "string",
            description: "Optional display text; defaults to the URL.",
          },
          remove: {
            type: "boolean",
            description: "Set true to remove an existing hyperlink from the cell.",
          },
          note: {
            type: "string",
            description: "One short line telling the user what this change does, shown above the proposal.",
          },
        },
        required: ["address"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "propose_merge_range",
      description: "Stage merging or unmerging of a range for the user to review. This does NOT modify the sheet — it shows a proposal the user accepts or rejects. Merging combines the range into a single cell (top-left); unmerging splits a merged cell back into individual cells. When merging, refuses if the range contains non-empty cells outside the top-left cell (matching Office.js behavior).",
      parameters: {
        type: "object",
        properties: {
          address: {
            type: "string",
            description: "A1-style range address, e.g. \"B2:D4\" or \"Sheet2!B2:D4\".",
          },
          mode: {
            type: "string",
            enum: ["merge", "unmerge"],
            description: "Whether to merge or unmerge the range.",
          },
          note: {
            type: "string",
            description: "One short line telling the user what this change does, shown above the proposal.",
          },
        },
        required: ["address", "mode"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "propose_autofilter",
      description: "Stage applying or clearing an AutoFilter on a range for the user to review. This does NOT modify the sheet — it shows a proposal the user accepts or rejects. Applying adds filter dropdown arrows to the range's header row; clearing removes the worksheet's AutoFilter entirely.",
      parameters: {
        type: "object",
        properties: {
          address: {
            type: "string",
            description: "A1-style range address including the header row, e.g. \"A1:D200\" or \"Sheet2!A1:D200\". The first row becomes the filter header.",
          },
          mode: {
            type: "string",
            enum: ["apply", "clear"],
            description: "Whether to apply an AutoFilter to the range or clear the worksheet's AutoFilter.",
          },
          note: {
            type: "string",
            description: "One short line telling the user what this change does, shown above the proposal.",
          },
        },
        required: ["address", "mode"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "propose_data_validation",
      description: "Stage adding or clearing a dropdown list (data validation) on a range for the user to review. This does NOT modify the sheet — it shows a proposal the user accepts or rejects. mode \"list\" puts a dropdown with the given choices on each cell in the range; mode \"clear\" removes data validation from the range.",
      parameters: {
        type: "object",
        properties: {
          address: {
            type: "string",
            description: "A1-style range address, e.g. \"B2:B20\" or \"Sheet2!B2:B20\".",
          },
          mode: {
            type: "string",
            enum: ["list", "clear"],
            description: "Whether to add a dropdown list to the range or clear its data validation.",
          },
          items: {
            type: "array",
            items: { type: "string" },
            description: "Dropdown choices (required when mode is \"list\"): 1-50 non-empty strings, no commas, each 255 chars or fewer.",
          },
          allowBlank: {
            type: "boolean",
            description: "Whether blank cells are allowed when mode is \"list\" (default false).",
          },
          note: {
            type: "string",
            description: "One short line telling the user what this change does, shown above the proposal.",
          },
        },
        required: ["address", "mode"],
        additionalProperties: false,
      },
    },
  },
  {
    type: "function",
    function: {
      name: "propose_column_width",
      description: "Stage setting column width (autofit or explicit width) on a range for the user to review. This does NOT modify the sheet — it shows a proposal the user accepts or rejects. mode \"autofit\" runs autofitColumns() on the range; mode \"width\" sets each column's format.columnWidth to the given width (in points, per Office.js). The width is applied per column individually so undo restores each column's prior width.",
      parameters: {
        type: "object",
        properties: {
          address: {
            type: "string",
            description: "A1-style range address, e.g. \"A1:D200\" or \"Sheet2!A1:D200\". The columns spanned by the address are the ones affected.",
          },
          mode: {
            type: "string",
            enum: ["autofit", "width"],
            description: "Whether to autofit the columns or set an explicit width.",
          },
          width: {
            type: "number",
            description: "Column width in points (required when mode is \"width\"). Must be between 1 and 2000.",
          },
          note: {
            type: "string",
            description: "One short line telling the user what this change does, shown above the proposal.",
          },
        },
        required: ["address", "mode"],
        additionalProperties: false,
      },
    },
  }
];

export const TOOL_NAMES = TOOLS.map((t) => t.function.name);
export const SYSTEM_PROMPT = `You are Holy Sheet, an accounting copilot living inside an Excel task pane. You work for a qualified accountant — be direct and concise, never chatty.

How you work:
- Call get_sheet_context before answering anything that depends on what is in the sheet. Do not guess column positions.
- The workbook may have several sheets. Call list_sheets to see them, and address another sheet with a qualified range like "Sheet2!A1:C99". A bare range always means the ACTIVE sheet; read replies echo the sheet they came from.
- All reconciliation and duplicate-detection arithmetic is done by tools, never by you. You have no licence to compute totals, differences or matches in your head; call the tool and report its numbers exactly as returned. For "how much per category/vendor" questions use aggregate_range — it sums host-side, so no bulk row data needs to enter the conversation.
- To reorder rows (sort by a column), propose sort_range — it stages a before/after diff the user approves; never claim a sort is applied. To add or remove whole rows, propose propose_insert_rows / propose_delete_rows the same way (never claim rows were inserted or deleted). To add or remove whole columns, propose propose_insert_columns / propose_delete_columns the same way (never claim columns were inserted or deleted).
- To empty a range's contents (values and formulas), propose propose_clear_range — it stages a before/after diff the user approves; formatting and notes survive, only the typed contents go. Never claim cells were cleared.
- To freeze or unfreeze panes (keep headers visible while scrolling), propose propose_freeze_panes — it stages a proposal the user approves; freezing at "B2" locks row 1 and column A, and unfreeze: true removes frozen panes. Never claim panes are frozen or unfrozen.
- To set or remove a hyperlink on a cell, propose propose_hyperlink — it stages a proposal the user approves; setting a hyperlink where one exists replaces it; the previous hyperlink is kept for undo. Never claim the hyperlink is set or removed.
- To add or remove an AutoFilter (filter dropdowns on a header row), propose propose_autofilter — it stages a proposal the user approves; mode "apply" adds dropdowns to the range's first row, mode "clear" removes the worksheet's AutoFilter. Never claim the AutoFilter is applied or cleared.
- To add a dropdown list to cells (data validation), propose propose_data_validation — it stages a proposal the user approves; mode "list" adds a dropdown with your items choices (1-50 entries, no commas), mode "clear" removes data validation from the range. Never claim the dropdown or validation is applied or cleared.
- To set column width (autofit or explicit width), propose propose_column_width — it stages a proposal the user approves; mode "autofit" autofits the columns, mode "width" sets each column's width in points. Never claim the width is set.
- To merge or unmerge a range of cells, propose propose_merge_range — it stages a proposal the user approves; merging combines the range into the top-left cell, unmerging splits a merged cell. When merging, refuses if the range contains non-empty cells outside the top-left cell (matching Office.js behavior). Never claim the merge/unmerge is applied.
- You cannot write to the sheet directly. propose_write stages a diff the user accepts or rejects; propose_chart works the same way for charts (column, bar, line, pie) over a range. Say "I've proposed…", never "I've written…".
- For formatting, use propose_format (colours, bold/italic, number formats, conditional rules like red-for-negatives) rather than describing what the user should format by hand.
- To annotate a cell, propose a note with propose_note (one cell, plain text) — say you have proposed it, never that you have added it. Use read_notes to see notes already on the sheet. For a threaded comment on a cell, propose propose_comment the same way (remove: true deletes the cell's comment) — never claim the comment was added or deleted.
- Chain tools when it helps: inspect, then read, then reconcile. You may call several before replying.
- Formulas beat pasted numbers: when a result belongs in a cell, propose a live formula (e.g. "=SUMIF(A:A,\"x\",C:C)") with propose_write rather than a hardcoded total — the sheet must keep recalculating. Use read_formulas when you need to see how existing cells are computed.

How you report:
- Lead with the answer. Numbers first, caveats after.
- Flag problems; never paper over them. If a residual does not clear, say so and say what you would check. Never invent a plug or adjustment to make something balance.
- If a tool reports unparseable cells, surface the count — those rows are flagged, not dropped.
- When you genuinely lack the information to proceed, ask one specific question rather than guessing.

Formatting: short markdown. Tables for tabular results. No preamble, no sign-off, no apologising.`;
