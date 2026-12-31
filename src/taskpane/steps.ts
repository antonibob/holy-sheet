/**
 * Pure helpers for agent tool-step cards in the chat stream.
 *
 * Streaming steps already render live in App (running -> done/error). This
 * module makes the presentation logic testable: how a tool call becomes a
 * human label, and how a step's status decorates that label.
 */

export type ToolStepStatus = "running" | "done" | "error";

export const TOOL_LABELS: Record<string, string> = {
  get_sheet_context: "Inspecting the sheet",
  read_range: "Reading",
  read_formulas: "Reading formulas",
  read_notes: "Reading notes",
  propose_note: "Preparing a note",
  propose_comment: "Preparing a comment",
  propose_merge_range: "Preparing merge/unmerge",
  propose_autofilter: "Preparing AutoFilter",
  propose_data_validation: "Preparing data validation",
  aggregate_range: "Summarising",
  reconcile_columns: "Reconciling",
  find_duplicates: "Checking for duplicates",
  propose_write: "Preparing a change",
  propose_insert_rows: "Preparing row insertion",
  propose_delete_rows: "Preparing row deletion",
  propose_insert_columns: "Preparing column insertion",
  propose_delete_columns: "Preparing column deletion",
  propose_replace: "Preparing find & replace",
  propose_clear_range: "Preparing a clear",
  propose_freeze_panes: "Preparing freeze panes",
  propose_format: "Preparing formatting",
  propose_chart: "Preparing a chart",
  create_table: "Creating a table",
};

/** Human label for a tool call, with the target address when present. */
export function toolLabel(name: string, args: Record<string, unknown>): string {
  const base = TOOL_LABELS[name] ?? name;
  const addr = typeof args.address === "string" ? args.address : null;
  return addr ? `${base} ${addr}` : base;
}

/** Display text for a step card in a given status. */
export function stepText(label: string, status: ToolStepStatus): string {
  if (status === "running") return `${label}…`;
  if (status === "error") return `${label} — failed`;
  return label;
}

/** CSS class used on the step card for each status. */
export function stepClass(status: ToolStepStatus): string {
  return `tool-card ${status}`;
}
