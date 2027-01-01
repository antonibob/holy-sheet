import { useCallback, useEffect, useRef, useState } from "react";
import {
  fetchToolCapableModels,
  type ChatMessage,
  type ModelOption,
} from "../model/client.js";
import { SYSTEM_PROMPT } from "../model/tools.js";
import type { ToolCall, ToolResult } from "../model/tools.js";
import { createExecutor, type PendingChart, type PendingFormat, type PendingFreezePanes, type PendingNote, type PendingSheetDelete, type PendingSheetRename, type PendingWrite, type PendingHyperlink, type PendingComment, type PendingMerge, type PendingAutoFilter, type PendingDataValidation } from "../office/executor.js";
import {
  applyChart,
  applyComment,
  applyFormat,
  applyFreezePanes,
  applyHyperlink,
  applyMerge,
  applyAutoFilter,
  applyDataValidation,
  applyNote,
  applyWrite,
  excelHost,
  isInExcel,
  revertFormat,
  revertFreezePanes,
  revertHyperlink,
  revertMerge,
  revertAutoFilter,
  revertDataValidation,
  revertNote,
  revertWrite,
  revertComment,
  type AppliedFormat,
  type AppliedFreezePanes,
  type AppliedHyperlink,
  type AppliedMerge,
  type AppliedAutoFilter,
  type AppliedDataValidation,
  type AppliedNote,
  type AppliedWrite,
  type AppliedComment,
} from "../office/excelHost.js";
import { runAgent, trimHistory, type AgentEvent } from "./agent.js";
import { restoreConversation, serializeConversation, trimToLastUserExchange, truncateToUserTurn } from "./history.js";
import { suggestFollowUps } from "./followups.js";
import { toolLabel, stepText, stepClass } from "./steps.js";
import { Markdown } from "./markdown.js";
import {
  IconAlert,
  IconCheck,
  IconNewChat,
  IconSend,
  IconSettings,
  IconSpinner,
  IconStop,
} from "./icons.js";
import "./App.css";

const STORAGE_KEY = "ai-closer-config";
const CONVO_KEY = "ai-closer-conversation";
const FALLBACK_MODEL = "anthropic/claude-3.5-sonnet";

interface Config {
  apiKey: string;
  model: string;
  /** Enable prompt caching if the provider supports it (e.g. OpenRouter). */
  promptCache?: boolean;
  /** Model to use for cheap tool-call turns when routing is enabled. */
  toolModel?: string;
  /** Enable routing to toolModel for short user messages. */
  enableToolModelRouting?: boolean;
}

function loadConfig(): Config {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw) as Partial<Config>;
      return {
        apiKey: typeof parsed.apiKey === "string" ? parsed.apiKey : "",
        model: typeof parsed.model === "string" && parsed.model ? parsed.model : FALLBACK_MODEL,
        promptCache: typeof parsed.promptCache === "boolean" ? parsed.promptCache : false,
        toolModel: typeof parsed.toolModel === "string" ? parsed.toolModel : undefined,
        enableToolModelRouting: typeof parsed.enableToolModelRouting === "boolean" ? parsed.enableToolModelRouting : false,
      };
    }
  } catch {
    /* corrupt or unavailable storage is not worth failing the pane over */
  }
  return {
    apiKey: "",
    model: FALLBACK_MODEL,
    promptCache: false,
    toolModel: undefined,
    enableToolModelRouting: false 
  };
}

function saveConfig(c: Config) {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(c));
  } catch {
    /* ignore */
  }
}

/** What the user sees. Distinct from the model-facing message list. */
type Entry =
  | { kind: "user"; id: string; text: string }
  | { kind: "assistant"; id: string; text: string; streaming: boolean }
  | { kind: "tool"; id: string; label: string; status: "running" | "done" | "error"; detail?: string }
  | { kind: "error"; id: string; text: string }
  | {
      kind: "write";
      id: string;
      write: PendingWrite;
      status: "pending" | "applied" | "reverted" | "rejected";
      applied?: AppliedWrite;
      error?: string;
    }
  | {
      kind: "format";
      id: string;
      format: PendingFormat;
      status: "pending" | "applied" | "reverted" | "rejected";
      applied?: AppliedFormat;
      error?: string;
    }
  | {
      kind: "chart";
      id: string;
      chart: PendingChart;
      status: "pending" | "applied" | "rejected";
      error?: string;
    }
  | {
      kind: "sheet-rename";
      id: string;
      rename: PendingSheetRename;
      status: "pending" | "applied" | "rejected";
      error?: string;
    }
  | {
      kind: "sheet-delete";
      id: string;
      del: PendingSheetDelete;
      status: "pending" | "applied" | "rejected";
      error?: string;
    }
  | {
      kind: "note";
      id: string;
      note: PendingNote;
      status: "pending" | "applied" | "reverted" | "rejected";
      applied?: AppliedNote;
      error?: string;
    }
  | {
      kind: "freeze";
      id: string;
      freeze: PendingFreezePanes;
      status: "pending" | "applied" | "reverted" | "rejected";
      applied?: AppliedFreezePanes;
      error?: string;
    }
  | {
      kind: "hyperlink";
      id: string;
      hyperlink: PendingHyperlink;
      status: "pending" | "applied" | "reverted" | "rejected";
      applied?: AppliedHyperlink;
      error?: string;
    }
  | {
      kind: "comment";
      id: string;
      comment: PendingComment;
      status: "pending" | "applied" | "reverted" | "rejected";
      applied?: AppliedComment;
      error?: string;
    }
  | {
      kind: "merge";
      id: string;
      merge: PendingMerge;
      status: "pending" | "applied" | "reverted" | "rejected";
      applied?: AppliedMerge;
      error?: string;
    }
  | {
      kind: "autofilter";
      id: string;
      autofilter: PendingAutoFilter;
      status: "pending" | "applied" | "reverted" | "rejected";
      applied?: AppliedAutoFilter;
      error?: string;
    }
  | {
      kind: "data-validation";
      id: string;
      validation: PendingDataValidation;
      status: "pending" | "applied" | "reverted" | "rejected";
      applied?: AppliedDataValidation;
      error?: string;
    };



let idSeq = 0;
const nextId = () => `e${++idSeq}`;

function cellText(v: unknown): string {
  return v === null || v === undefined ? "" : String(v);
}

/** Before/after grid for a staged change. */
function WriteDiff({ entry, onAccept, onReject, onRevert }: {
  entry: Extract<Entry, { kind: "write" }>;
  onAccept: () => void;
  onReject: () => void;
  onRevert: () => void;
}) {
  const { write, status } = entry;
  const preview = write.values.slice(0, 8);
  return (
    <div className={`write-card ${status}`}>
      <div className="write-head">
        <span className="write-note">{write.note}</span>
        <span className="write-addr">{write.address}</span>
      </div>
      <div className="md-table-wrap">
        <table className="md-table diff-table">
          <tbody>
            {preview.map((row, ri) => (
              <tr key={ri}>
                {row.map((v, ci) => {
                  const was = cellText(write.before[ri]?.[ci]);
                  const now = cellText(v);
                  return (
                    <td key={ci} className={was !== now ? "changed" : undefined}>
                      {was && was !== now && <span className="was">{was}</span>}
                      <span className="now">{now}</span>
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      {write.values.length > preview.length && (
        <div className="write-more">+{write.values.length - preview.length} more row(s)</div>
      )}
      {entry.error && <div className="write-error">{entry.error}</div>}
      {status === "pending" && (
        <div className="write-actions">
          <button className="btn primary" onClick={onAccept}>Apply to sheet</button>
          <button className="btn ghost" onClick={onReject}>Discard</button>
        </div>
      )}
      {status === "applied" && (
        <div className="write-actions">
          <span className="write-state">Applied</span>
          <button className="btn ghost" onClick={onRevert}>Undo</button>
        </div>
      )}
      {status === "reverted" && <div className="write-state">Reverted</div>}
      {status === "rejected" && <div className="write-state">Discarded — sheet unchanged</div>}
    </div>
  );
}

/** Preview card for a staged cell-note proposal. */
function NoteCard({ entry, onAccept, onReject, onRevert }: {
  entry: Extract<Entry, { kind: "note" }>;
  onAccept: () => void;
  onReject: () => void;
  onRevert: () => void;
}) {
  const { note, status } = entry;
  return (
    <div className={`write-card ${status}`}>
      <div className="write-head">
        <span className="write-note">Proposed cell note</span>
        <span className="write-addr">{note.address}</span>
      </div>
      <div className="format-preview">{note.text}</div>
      {entry.error && <div className="write-error">{entry.error}</div>}
      {status === "pending" && (
        <div className="write-actions">
          <button className="btn primary" onClick={onAccept}>Add note</button>
          <button className="btn ghost" onClick={onReject}>Discard</button>
        </div>
      )}
      {status === "applied" && (
        <div className="write-actions">
          <span className="write-state">Applied</span>
          <button className="btn ghost" onClick={onRevert}>Undo</button>
        </div>
      )}
      {status === "reverted" && <div className="write-state">Reverted</div>}
      {status === "rejected" && <div className="write-state">Discarded — sheet unchanged</div>}
    </div>
  );
}

/** Preview card for a staged freeze/unfreeze-panes proposal. */
function FreezeCard({ entry, onAccept, onReject, onRevert }: {
  entry: Extract<Entry, { kind: "freeze" }>;
  onAccept: () => void;
  onReject: () => void;
  onRevert: () => void;
}) {
  const { freeze, status } = entry;
  const unfreeze = !freeze.newState.frozen;
  const { frozenRows, frozenColumns } = freeze.newState;
  return (
    <div className={`write-card ${status}`}>
      <div className="write-head">
        <span className="write-note">{freeze.note}</span>
        <span className="write-addr">{freeze.address}</span>
      </div>
      <div className="format-preview">
        {unfreeze ? "Unfreeze all panes" : `Freeze ${frozenRows} row(s) and ${frozenColumns} column(s)`}
      </div>
      {entry.error && <div className="write-error">{entry.error}</div>}
      {status === "pending" && (
        <div className="write-actions">
          <button className="btn primary" onClick={onAccept}>{unfreeze ? "Unfreeze" : "Freeze"}</button>
          <button className="btn ghost" onClick={onReject}>Discard</button>
        </div>
      )}
      {status === "applied" && (
        <div className="write-actions">
          <span className="write-state">Applied</span>
          <button className="btn ghost" onClick={onRevert}>Undo</button>
        </div>
      )}
      {status === "reverted" && <div className="write-state">Reverted</div>}
      {status === "rejected" && <div className="write-state">Discarded — sheet unchanged</div>}
    </div>
  );
}

/** Preview card for a staged hyperlink proposal. */
function HyperlinkCard({ entry, onAccept, onReject, onRevert }: {
  entry: Extract<Entry, { kind: "hyperlink" }>;
  onAccept: () => void;
  onReject: () => void;
  onRevert: () => void;
}) {
  const { hyperlink, status } = entry;
  const removing = hyperlink.newState.url === null;
  return (
    <div className={`write-card ${status}`}>
      <div className="write-head">
        <span className="write-note">{hyperlink.note}</span>
        <span className="write-addr">{hyperlink.address}</span>
      </div>
      <div className="format-preview">
        {removing
          ? "Remove the hyperlink from this cell"
          : `Link to ${hyperlink.newState.url}${hyperlink.newState.text && hyperlink.newState.text !== hyperlink.newState.url ? ` (shown as “${hyperlink.newState.text}”)` : ""}`}
      </div>
      {entry.error && <div className="write-error">{entry.error}</div>}
      {status === "pending" && (
        <div className="write-actions">
          <button className="btn primary" onClick={onAccept}>{removing ? "Remove link" : "Add link"}</button>
          <button className="btn ghost" onClick={onReject}>Discard</button>
        </div>
      )}
      {status === "applied" && (
        <div className="write-actions">
          <span className="write-state">Applied</span>
          <button className="btn ghost" onClick={onRevert}>Undo</button>
        </div>
      )}
      {status === "reverted" && <div className="write-state">Reverted</div>}
      {status === "rejected" && <div className="write-state">Discarded — sheet unchanged</div>}
    </div>
  );
}

/** Preview card for a staged merge/unmerge proposal. */
function MergeRangeCard({ entry, onAccept, onReject, onRevert }: {
  entry: Extract<Entry, { kind: "merge" }>;
  onAccept: () => void;
  onReject: () => void;
  onRevert: () => void;
}) {
  const { merge, status } = entry;
  return (
    <div className={`write-card ${status}`}>
      <div className="write-head">
        <span className="write-note">{merge.note}</span>
        <span className="write-addr">{merge.address}</span>
      </div>
      <div className="format-preview">
        {merge.mode === "merge"
          ? "Merge these cells into one (top-left value is kept)"
          : "Unmerge these cells back into individual cells"}
      </div>
      {entry.error && <div className="write-error">{entry.error}</div>}
      {status === "pending" && (
        <div className="write-actions">
          <button className="btn primary" onClick={onAccept}>{merge.mode === "merge" ? "Merge" : "Unmerge"}</button>
          <button className="btn ghost" onClick={onReject}>Discard</button>
        </div>
      )}
      {status === "applied" && (
        <div className="write-actions">
          <span className="write-state">Applied</span>
          <button className="btn ghost" onClick={onRevert}>Undo</button>
        </div>
      )}
      {status === "reverted" && <div className="write-state">Reverted</div>}
      {status === "rejected" && <div className="write-state">Discarded — sheet unchanged</div>}
    </div>
  );
}

/** Preview card for a staged AutoFilter apply/clear proposal. */
function AutoFilterCard({ entry, onAccept, onReject, onRevert }: {
  entry: Extract<Entry, { kind: "autofilter" }>;
  onAccept: () => void;
  onReject: () => void;
  onRevert: () => void;
}) {
  const { autofilter, status } = entry;
  return (
    <div className={`write-card ${status}`}>
      <div className="write-head">
        <span className="write-note">{autofilter.note}</span>
        <span className="write-addr">{autofilter.address}</span>
      </div>
      <div className="format-preview">
        {autofilter.mode === "apply"
          ? "Add an AutoFilter — filter dropdowns on this range's first row"
          : "Clear the worksheet's AutoFilter"}
      </div>
      {entry.error && <div className="write-error">{entry.error}</div>}
      {status === "pending" && (
        <div className="write-actions">
          <button className="btn primary" onClick={onAccept}>{autofilter.mode === "apply" ? "Apply" : "Clear"}</button>
          <button className="btn ghost" onClick={onReject}>Discard</button>
        </div>
      )}
      {status === "applied" && (
        <div className="write-actions">
          <span className="write-state">Applied</span>
          <button className="btn ghost" onClick={onRevert}>Undo</button>
        </div>
      )}
      {status === "reverted" && <div className="write-state">Reverted</div>}
      {status === "rejected" && <div className="write-state">Discarded — sheet unchanged</div>}
    </div>
  );
}

/** Preview card for a staged data-validation (dropdown list) proposal. */
function DataValidationCard({ entry, onAccept, onReject, onRevert }: {
  entry: Extract<Entry, { kind: "data-validation" }>;
  onAccept: () => void;
  onReject: () => void;
  onRevert: () => void;
}) {
  const { validation, status } = entry;
  return (
    <div className={`write-card ${status}`}>
      <div className="write-head">
        <span className="write-note">{validation.note}</span>
        <span className="write-addr">{validation.address}</span>
      </div>
      <div className="format-preview">
        {validation.mode === "list"
          ? `Dropdown list: ${validation.items.join(" · ")}${validation.allowBlank ? " (blanks allowed)" : ""}`
          : "Clear data validation from this range"}
      </div>
      {entry.error && <div className="write-error">{entry.error}</div>}
      {status === "pending" && (
        <div className="write-actions">
          <button className="btn primary" onClick={onAccept}>{validation.mode === "list" ? "Add dropdown" : "Clear"}</button>
          <button className="btn ghost" onClick={onReject}>Discard</button>
        </div>
      )}
      {status === "applied" && (
        <div className="write-actions">
          <span className="write-state">Applied</span>
          <button className="btn ghost" onClick={onRevert}>Undo</button>
        </div>
      )}
      {status === "reverted" && <div className="write-state">Reverted</div>}
      {status === "rejected" && <div className="write-state">Discarded — sheet unchanged</div>}
    </div>
  );
}

/** Preview card for a staged cell-comment proposal. */
function CommentCard({ entry, onAccept, onReject, onRevert }: {
  entry: Extract<Entry, { kind: "comment" }>;
  onAccept: () => void;
  onReject: () => void;
  onRevert: () => void;
}) {
  const { comment, status } = entry;
  const deleting = comment.newState.text === null;
  return (
    <div className={`write-card ${status}`}>
      <div className="write-head">
        <span className="write-note">{comment.note}</span>
        <span className="write-addr">{comment.address}</span>
      </div>
      <div className="format-preview">
        {deleting ? "Delete the comment on this cell" : comment.newState.text}
      </div>
      {entry.error && <div className="write-error">{entry.error}</div>}
      {status === "pending" && (
        <div className="write-actions">
          <button className="btn primary" onClick={onAccept}>{deleting ? "Delete comment" : "Add comment"}</button>
          <button className="btn ghost" onClick={onReject}>Discard</button>
        </div>
      )}
      {status === "applied" && (
        <div className="write-actions">
          <span className="write-state">Applied</span>
          <button className="btn ghost" onClick={onRevert}>Undo</button>
        </div>
      )}
      {status === "reverted" && <div className="write-state">Reverted</div>}
      {status === "rejected" && <div className="write-state">Discarded — sheet unchanged</div>}
    </div>
  );
}

/** Preview card for a staged formatting proposal. */
function FormatCard({ entry, onAccept, onReject, onRevert }: {
  entry: Extract<Entry, { kind: "format" }>;
  onAccept: () => void;
  onReject: () => void;
  onRevert: () => void;
}) {
  const { format: pending, status } = entry;
  const { format, conditional } = pending;
  const chips: string[] = [];
  if (format.fill) chips.push("fill");
  if (format.fontColor) chips.push("font colour");
  if (format.bold !== undefined) chips.push(format.bold ? "bold" : "not bold");
  if (format.italic !== undefined) chips.push(format.italic ? "italic" : "not italic");
  if (format.numberFormat) chips.push(`number format ${format.numberFormat}`);
  return (
    <div className={`write-card ${status}`}>
      <div className="write-head">
        <span className="write-note">{pending.note}</span>
        <span className="write-addr">{pending.address}</span>
      </div>
      <div className="format-preview">
        {chips.map((c) => (
          <span key={c} className="format-chip" style={format.fill ? { background: format.fill, color: format.fontColor } : undefined}>
            {c}
          </span>
        ))}
        {conditional && (
          <span className="format-chip conditional" style={conditional.style.fill ? { background: conditional.style.fill, color: conditional.style.fontColor } : undefined}>
            when {conditional.when}
          </span>
        )}
      </div>
      {entry.error && <div className="write-error">{entry.error}</div>}
      {status === "pending" && (
        <div className="write-actions">
          <button className="btn primary" onClick={onAccept}>Apply to sheet</button>
          <button className="btn ghost" onClick={onReject}>Discard</button>
        </div>
      )}
      {status === "applied" && (
        <div className="write-actions">
          <span className="write-state">Applied</span>
          <button className="btn ghost" onClick={onRevert}>Undo</button>
        </div>
      )}
      {status === "reverted" && <div className="write-state">Reverted</div>}
      {status === "rejected" && <div className="write-state">Discarded — sheet unchanged</div>}
    </div>
  );
}
function ChartCard({ entry, onAccept, onReject }: {
  entry: Extract<Entry, { kind: "chart" }>;
  onAccept: () => void;
  onReject: () => void;
}) {
  const { chart, status } = entry;
  return (
    <div className={`write-card ${status}`}>
      <div className="write-head">
        <span className="write-note">{chart.title ?? `Proposed ${chart.chartType} chart`}</span>
        <span className="write-addr">{chart.address}</span>
      </div>
      <div className="md-table-wrap">
        <span className="write-state">{chart.chartType} chart over {chart.address}</span>
      </div>
      {entry.error && <div className="write-error">{entry.error}</div>}
      {status === "pending" && (
        <div className="write-actions">
          <button className="btn primary" onClick={onAccept}>Insert chart</button>
          <button className="btn ghost" onClick={onReject}>Discard</button>
        </div>
      )}
      {status === "applied" && <div className="write-state">Inserted</div>}
      {status === "rejected" && <div className="write-state">Discarded — sheet unchanged</div>}
    </div>
  );
}
function SheetActionCard({ note, status, error, acceptLabel, onAccept, onReject }: {
  note: string;
  status: "pending" | "applied" | "rejected";
  error?: string;
  acceptLabel: string;
  onAccept: () => void;
  onReject: () => void;
}) {
  return (
    <div className={`write-card ${status}`}>
      <div className="write-head">
        <span className="write-note">{note}</span>
      </div>
      {error && <div className="write-error">{error}</div>}
      {status === "pending" && (
        <div className="write-actions">
          <button className="btn primary" onClick={onAccept}>{acceptLabel}</button>
          <button className="btn ghost" onClick={onReject}>Discard</button>
        </div>
      )}
      {status === "applied" && <div className="write-state">Done</div>}
      {status === "rejected" && <div className="write-state">Discarded — sheet unchanged</div>}
    </div>
  );
}
export function App() {
  const [config, setConfig] = useState<Config>(loadConfig);
  const [apiKeyDraft, setApiKeyDraft] = useState(config.apiKey);
  const [modelDraft, setModelDraft] = useState(config.model);
  const [models, setModels] = useState<ModelOption[]>([]);
  const [modelsError, setModelsError] = useState<string | null>(null);
  const [loadingModels, setLoadingModels] = useState(false);
  const [settingsOpen, setSettingsOpen] = useState(!config.apiKey);
  const [entries, setEntries] = useState<Entry[]>([]);
  const [input, setInput] = useState("");
  const [busy, setBusy] = useState(false);
  const [spend, setSpend] = useState(0);
  /** Tappable next questions, derived from the last run's tool results. */
  const [followUps, setFollowUps] = useState<string[]>([]);
  const [editing, setEditing] = useState<{ id: string; draft: string } | null>(null);

  // The model-facing transcript, kept separately from what we render.
  // Restored across pane reloads so the conversation survives reopening the
  // workbook; the system prompt is always fresh, never replayed from storage.
  const [restoredTurns] = useState<ChatMessage[]>(() => {
    try {
      return restoreConversation(localStorage.getItem(CONVO_KEY)) ?? [];
    } catch {
      return []; // storage unavailable (rare hosts): degrade to a fresh chat
    }
  });
  const convo = useRef<ChatMessage[]>([
    { role: "system", content: SYSTEM_PROMPT },
    ...restoredTurns,
  ]);
  const abort = useRef<AbortController | null>(null);
  const scrollRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    scrollRef.current?.scrollTo({ top: scrollRef.current.scrollHeight, behavior: "smooth" });
  }, [entries, busy]);

  // Surface the restored turns in the pane so history is visible, not just
  // replayed to the model silently.
  useEffect(() => {
    if (restoredTurns.length === 0) return;
    setEntries(
      restoredTurns.map((m) =>
        m.role === "user"
          ? { kind: "user" as const, id: nextId(), text: m.content }
          : { kind: "assistant" as const, id: nextId(), text: m.content, streaming: false },
      ),
    );
    // Runs once on mount; restoredTurns is fixed by the lazy initialiser.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  /** Persist the restorable transcript; null clears stored history. */
  const persistConvo = useCallback(() => {
    try {
      const raw = serializeConversation(convo.current);
      if (raw === null) localStorage.removeItem(CONVO_KEY);
      else localStorage.setItem(CONVO_KEY, raw);
    } catch {
      /* storage full or unavailable — persistence is best-effort */
    }
  }, []);

  const newChat = useCallback(() => {
    if (busy) return;
    convo.current = [{ role: "system", content: SYSTEM_PROMPT }];
    setEntries([]);
    setFollowUps([]);
    try {
      localStorage.removeItem(CONVO_KEY);
    } catch {
      /* ignore */
    }
  }, [busy]);

  const push = useCallback((e: Entry) => setEntries((xs) => [...xs, e]), []);
  const patch = useCallback((id: string, fn: (e: Entry) => Entry) => {
    setEntries((xs) => xs.map((e) => (e.id === id ? fn(e) : e)));
  }, []);

  // Which key we have already tried, so a failed fetch is not retried forever.
  const modelsTriedFor = useRef<string | null>(null);

  /** Pull the model catalogue so the picker only offers models that can
   *  actually drive tools. A stale hardcoded slug 404s every request, which
   *  is indistinguishable from the add-in being broken. */
  const refreshModels = useCallback(async (key: string) => {
    modelsTriedFor.current = key;
    setLoadingModels(true);
    setModelsError(null);
    const res = await fetchToolCapableModels({ apiKey: key });
    setLoadingModels(false);
    if (!res.ok) {
      setModelsError(res.error ?? "Could not load models.");
      return;
    }
    setModels(res.models);
  }, []);

  // Load the catalogue once when settings first open. Changing the key
  // refreshes it on blur, not on every keystroke.
  useEffect(() => {
    if (settingsOpen && modelsTriedFor.current === null) {
      void refreshModels(apiKeyDraft);
    }
  }, [settingsOpen, apiKeyDraft, refreshModels]);

  const refreshIfKeyChanged = () => {
    if (modelsTriedFor.current !== apiKeyDraft) void refreshModels(apiKeyDraft);
  };

  const acceptWrite = useCallback(
    async (id: string, write: PendingWrite) => {
      try {
        const applied = await applyWrite(write);
        patch(id, (e) => (e.kind === "write" ? { ...e, status: "applied", applied } : e));
      } catch (err) {
        patch(id, (e) =>
          e.kind === "write"
            ? { ...e, error: err instanceof Error ? err.message : String(err) }
            : e,
        );
      }
    },
    [patch],
  );

  const acceptChart = useCallback(
    async (id: string, chart: PendingChart) => {
      try {
        await applyChart(chart);
        patch(id, (e) => (e.kind === "chart" ? { ...e, status: "applied" } : e));
      } catch (err) {
        patch(id, (e) =>
          e.kind === "chart"
            ? { ...e, error: err instanceof Error ? err.message : String(err) }
            : e,
        );
      }
    },
    [patch],
  );

  const acceptSheetRename = useCallback(
    async (id: string, rename: PendingSheetRename) => {
      try {
        await excelHost.renameWorksheet!(rename.oldName, rename.newName);
        patch(id, (e) => (e.kind === "sheet-rename" ? { ...e, status: "applied" } : e));
      } catch (err) {
        patch(id, (e) =>
          e.kind === "sheet-rename"
            ? { ...e, error: err instanceof Error ? err.message : String(err) }
            : e,
        );
      }
    },
    [patch],
  );

  const acceptSheetDelete = useCallback(
    async (id: string, del: PendingSheetDelete) => {
      try {
        await excelHost.deleteWorksheet!(del.name);
        patch(id, (e) => (e.kind === "sheet-delete" ? { ...e, status: "applied" } : e));
      } catch (err) {
        patch(id, (e) =>
          e.kind === "sheet-delete"
            ? { ...e, error: err instanceof Error ? err.message : String(err) }
            : e,
        );
      }
    },
    [patch],
  );

  const acceptNote = useCallback(
    async (id: string, pending: PendingNote) => {
      try {
        const applied = await applyNote(pending);
        patch(id, (e) => (e.kind === "note" ? { ...e, status: "applied", applied } : e));
      } catch (err) {
        patch(id, (e) =>
          e.kind === "note" ? { ...e, error: err instanceof Error ? err.message : String(err) } : e,
        );
      }
    },
    [patch],
  );

  const revertNoteEntry = useCallback(
    async (id: string, applied?: AppliedNote) => {
      if (!applied) return;
      try {
        await revertNote(applied);
        patch(id, (e) => (e.kind === "note" ? { ...e, status: "reverted" } : e));
      } catch (err) {
        patch(id, (e) =>
          e.kind === "note" ? { ...e, error: err instanceof Error ? err.message : String(err) } : e,
        );
      }
    },
    [patch],
  );

  const acceptFreeze = useCallback(
    async (id: string, pending: PendingFreezePanes) => {
      try {
        const applied = await applyFreezePanes(pending);
        patch(id, (e) => (e.kind === "freeze" ? { ...e, status: "applied", applied } : e));
      } catch (err) {
        patch(id, (e) =>
          e.kind === "freeze" ? { ...e, error: err instanceof Error ? err.message : String(err) } : e,
        );
      }
    },
    [patch],
  );

  const revertFreezeEntry = useCallback(
    async (id: string, applied?: AppliedFreezePanes) => {
      if (!applied) return;
      try {
        await revertFreezePanes(applied);
        patch(id, (e) => (e.kind === "freeze" ? { ...e, status: "reverted" } : e));
      } catch (err) {
        patch(id, (e) =>
          e.kind === "freeze" ? { ...e, error: err instanceof Error ? err.message : String(err) } : e,
        );
      }
    },
    [patch],
  );

  const acceptHyperlink = useCallback(
    async (id: string, pending: PendingHyperlink) => {
      try {
        const applied = await applyHyperlink(pending);
        patch(id, (e) => (e.kind === "hyperlink" ? { ...e, status: "applied", applied } : e));
      } catch (err) {
        patch(id, (e) =>
          e.kind === "hyperlink" ? { ...e, error: err instanceof Error ? err.message : String(err) } : e,
        );
      }
    },
    [patch],
  );

  const revertHyperlinkEntry = useCallback(
    async (id: string, applied?: AppliedHyperlink) => {
      if (!applied) return;
      try {
        await revertHyperlink(applied);
        patch(id, (e) => (e.kind === "hyperlink" ? { ...e, status: "reverted" } : e));
      } catch (err) {
        patch(id, (e) =>
          e.kind === "hyperlink" ? { ...e, error: err instanceof Error ? err.message : String(err) } : e,
        );
      }
    },
    [patch],
  );

  const acceptMerge = useCallback(
    async (id: string, pending: PendingMerge) => {
      try {
        const applied = await applyMerge(pending);
        patch(id, (e) => (e.kind === "merge" ? { ...e, status: "applied", applied } : e));
      } catch (err) {
        patch(id, (e) =>
          e.kind === "merge" ? { ...e, error: err instanceof Error ? err.message : String(err) } : e,
        );
      }
    },
    [patch],
  );

  const revertMergeEntry = useCallback(
    async (id: string, applied?: AppliedMerge) => {
      if (!applied) return;
      try {
        await revertMerge(applied);
        patch(id, (e) => (e.kind === "merge" ? { ...e, status: "reverted" } : e));
      } catch (err) {
        patch(id, (e) =>
          e.kind === "merge" ? { ...e, error: err instanceof Error ? err.message : String(err) } : e,
        );
      }
    },
    [patch],
  );

  const acceptAutoFilter = useCallback(
    async (id: string, pending: PendingAutoFilter) => {
      try {
        const applied = await applyAutoFilter(pending);
        patch(id, (e) => (e.kind === "autofilter" ? { ...e, status: "applied", applied } : e));
      } catch (err) {
        patch(id, (e) =>
          e.kind === "autofilter" ? { ...e, error: err instanceof Error ? err.message : String(err) } : e,
        );
      }
    },
    [patch],
  );

  const revertAutoFilterEntry = useCallback(
    async (id: string, applied?: AppliedAutoFilter) => {
      if (!applied) return;
      try {
        await revertAutoFilter(applied);
        patch(id, (e) => (e.kind === "autofilter" ? { ...e, status: "reverted" } : e));
      } catch (err) {
        patch(id, (e) =>
          e.kind === "autofilter" ? { ...e, error: err instanceof Error ? err.message : String(err) } : e,
        );
      }
    },
    [patch],
  );

  const acceptDataValidation = useCallback(
    async (id: string, pending: PendingDataValidation) => {
      try {
        const applied = await applyDataValidation(pending);
        patch(id, (e) => (e.kind === "data-validation" ? { ...e, status: "applied", applied } : e));
      } catch (err) {
        patch(id, (e) =>
          e.kind === "data-validation" ? { ...e, error: err instanceof Error ? err.message : String(err) } : e,
        );
      }
    },
    [patch],
  );

  const revertDataValidationEntry = useCallback(
    async (id: string, applied?: AppliedDataValidation) => {
      if (!applied) return;
      try {
        await revertDataValidation(applied);
        patch(id, (e) => (e.kind === "data-validation" ? { ...e, status: "reverted" } : e));
      } catch (err) {
        patch(id, (e) =>
          e.kind === "data-validation" ? { ...e, error: err instanceof Error ? err.message : String(err) } : e,
        );
      }
    },
    [patch],
  );

  const acceptComment = useCallback(
    async (id: string, pending: PendingComment) => {
      try {
        const applied = await applyComment(pending);
        patch(id, (e) => (e.kind === "comment" ? { ...e, status: "applied", applied } : e));
      } catch (err) {
        patch(id, (e) =>
          e.kind === "comment" ? { ...e, error: err instanceof Error ? err.message : String(err) } : e,
        );
      }
    },
    [patch],
  );

  const revertCommentEntry = useCallback(
    async (id: string, applied?: AppliedComment) => {
      if (!applied) return;
      try {
        await revertComment(applied);
        patch(id, (e) => (e.kind === "comment" ? { ...e, status: "reverted" } : e));
      } catch (err) {
        patch(id, (e) =>
          e.kind === "comment" ? { ...e, error: err instanceof Error ? err.message : String(err) } : e,
        );
      }
    },
    [patch],
  );

  const revert = useCallback(
    async (id: string, applied?: AppliedWrite) => {
      if (!applied) return;
      try {
        await revertWrite(applied);
        patch(id, (e) => (e.kind === "write" ? { ...e, status: "reverted" } : e));
      } catch (err) {
        patch(id, (e) =>
          e.kind === "write"
            ? { ...e, error: err instanceof Error ? err.message : String(err) }
            : e,
        );
      }
    },
    [patch],
  );

  const acceptFormat = useCallback(
    async (id: string, pending: PendingFormat) => {
      try {
        const applied = await applyFormat(pending);
        patch(id, (e) => (e.kind === "format" ? { ...e, status: "applied", applied } : e));
      } catch (err) {
        patch(id, (e) =>
          e.kind === "format"
            ? { ...e, error: err instanceof Error ? err.message : String(err) }
            : e,
        );
      }
    },
    [patch],
  );

  const revertFormatEntry = useCallback(
    async (id: string, applied?: AppliedFormat) => {
      if (!applied) return;
      try {
        await revertFormat(applied);
        patch(id, (e) => (e.kind === "format" ? { ...e, status: "reverted" } : e));
      } catch (err) {
        patch(id, (e) =>
          e.kind === "format"
            ? { ...e, error: err instanceof Error ? err.message : String(err) }
            : e,
        );
      }
    },
    [patch],
  );

  const send = useCallback(
    async (text: string) => {
      const prompt = text.trim();
      if (!prompt || busy) return;
      if (!config.apiKey) {
        setSettingsOpen(true);
        return;
      }
      setInput("");
      setFollowUps([]);
      push({ kind: "user", id: nextId(), text: prompt });
      setBusy(true);

      const controller = new AbortController();
      abort.current = controller;

      // One streaming bubble per assistant turn; tool cards land between turns.
      let bubbleId: string | null = null;
      const ensureBubble = () => {
        if (bubbleId === null) {
          bubbleId = nextId();
          push({ kind: "assistant", id: bubbleId, text: "", streaming: true });
        }
        return bubbleId;
      };

      const toolEntryIds = new Map<string, string>();
      // Every tool result of this run, for follow-up suggestions afterwards.
      const runCalls: Array<{ call: ToolCall; result: ToolResult }> = [];

      const onEvent = (ev: AgentEvent) => {
        switch (ev.type) {
          case "text": {
            const id = ensureBubble();
            patch(id, (e) => (e.kind === "assistant" ? { ...e, text: e.text + ev.delta } : e));
            break;
          }
          case "tool_start": {
            // Close the current bubble; anything after the tool is a new turn.
            if (bubbleId) {
              const done = bubbleId;
              patch(done, (e) => (e.kind === "assistant" ? { ...e, streaming: false } : e));
              bubbleId = null;
            }
            const id = nextId();
            toolEntryIds.set(ev.call.id, id);
            push({ kind: "tool", id, label: toolLabel(ev.call.name, ev.call.args), status: "running" });
            break;
          }
          case "tool_end": {
            const id = toolEntryIds.get(ev.call.id);
            runCalls.push({ call: ev.call, result: ev.result });
            if (!id) break;
            const payload = ev.result.content as { error?: string } | undefined;
            patch(id, (e) =>
              e.kind === "tool"
                ? {
                    ...e,
                    status: ev.result.isError ? "error" : "done",
                    detail: ev.result.isError ? payload?.error : undefined,
                  }
                : e,
            );
            break;
          }
          case "turn_end": {
            if (bubbleId) {
              patch(bubbleId, (e) => (e.kind === "assistant" ? { ...e, streaming: false } : e));
            } else if (ev.content) {
              push({ kind: "assistant", id: nextId(), text: ev.content, streaming: false });
            }
            break;
          }
          case "error": {
            if (bubbleId) {
              patch(bubbleId, (e) => (e.kind === "assistant" ? { ...e, streaming: false } : e));
              bubbleId = null;
            }
            push({ kind: "error", id: nextId(), text: ev.message });
            break;
          }
        }
      };

      const execute = createExecutor({
        host: excelHost,
        stageWrite: (write) => push({ kind: "write", id: nextId(), write, status: "pending" }),
        stageFormat: (format) => push({ kind: "format", id: nextId(), format, status: "pending" }),
        stageChart: (chart) => push({ kind: "chart", id: nextId(), chart, status: "pending" }),
        stageSheetRename: (rename) => push({ kind: "sheet-rename", id: nextId(), rename, status: "pending" }),
        stageSheetDelete: (del) => push({ kind: "sheet-delete", id: nextId(), del, status: "pending" }),
        stageNote: (note) => push({ kind: "note", id: nextId(), note, status: "pending" }),
        stageFreezePanes: (freeze) => push({ kind: "freeze", id: nextId(), freeze, status: "pending" }),
        stageHyperlink: (hyperlink) => push({ kind: "hyperlink", id: nextId(), hyperlink, status: "pending" }),
        stageComment: (comment) => push({ kind: "comment", id: nextId(), comment, status: "pending" }),
        stageMerge: (merge) => push({ kind: "merge", id: nextId(), merge, status: "pending" }),
        stageAutoFilter: (autofilter) => push({ kind: "autofilter", id: nextId(), autofilter, status: "pending" }),
        stageDataValidation: (validation) => push({ kind: "data-validation", id: nextId(), validation, status: "pending" }),
      });

      convo.current = trimHistory([...convo.current, { role: "user", content: prompt }]);

      const outcome = await runAgent({
        messages: convo.current,
        cfg: {
          apiKey: config.apiKey,
          model: config.model,
          signal: controller.signal,
          promptCache: config.promptCache,
          toolModel: config.toolModel,
          enableToolModelRouting: config.enableToolModelRouting,
        },
        execute,
        onEvent,
      });

      convo.current = trimHistory(outcome.messages);
      persistConvo();
      setSpend((s) => s + outcome.totalCost);
      setFollowUps(outcome.ok ? suggestFollowUps({ calls: runCalls }) : []);
      abort.current = null;
      setBusy(false);
    },
    [busy, config, push, patch, persistConvo],
  );

  const handleRetry = useCallback(() => {
    let lastUserIndex = -1;
    for (let i = entries.length - 1; i >= 0; i--) {
      if (entries[i]?.kind === "user") {
        lastUserIndex = i;
        break;
      }
    }
    if (lastUserIndex === -1) return;
    const lastUserEntry = entries[lastUserIndex];
    if (!lastUserEntry || lastUserEntry.kind !== "user") return;
    const lastUserText = lastUserEntry.text;
    const { trimmed, lastUser } = trimToLastUserExchange(convo.current);
    if (!lastUser) return;
    convo.current = trimmed;
    setEntries(entries.slice(0, lastUserIndex));
    setFollowUps([]);
    persistConvo();
    send(lastUserText);
  }, [entries, convo, send, persistConvo]);

  const hasRetryable = !busy && entries.some((e) => e.kind === "user");

  const handleEditSave = useCallback(
    (entryId: string, text: string) => {
      setEditing(null);
      const trimmedText = text.trim();
      if (!trimmedText || busy) return;
      const entryIndex = entries.findIndex((e) => e.id === entryId);
      if (entryIndex === -1 || entries[entryIndex]?.kind !== "user") return;
      let occurrence = 0;
      for (let i = 0; i < entryIndex; i++) {
        if (entries[i]?.kind === "user") occurrence++;
      }
      const trimmedConvo = truncateToUserTurn(convo.current, occurrence);
      if (!trimmedConvo) return;
      convo.current = trimmedConvo;
      setEntries(entries.slice(0, entryIndex));
      setFollowUps([]);
      persistConvo();
      send(trimmedText);
    },
    [busy, entries, convo, send, persistConvo],
  );

  const stop = () => abort.current?.abort();

  const applySettings = () => {
    const next = {
      ...config,
      apiKey: apiKeyDraft.trim(),
      model: modelDraft.trim() || FALLBACK_MODEL,
    };
    setConfig(next);
    saveConfig(next);
    setSettingsOpen(false);
  };

  const onKeyDown = (e: React.KeyboardEvent) => {
    if (e.key === "Enter" && !e.shiftKey) {
      e.preventDefault();
      void send(input);
    }
  };

  return (
    <div className="chat-app">
      <div className="chat-header">
        <img className="chat-logo" src="assets/icon-64.png" alt="" />
        <span className="chat-title">Holy Sheet</span>
        <span className={`status-dot ${config.apiKey ? "on" : ""}`} title={config.apiKey ? "Key set" : "No API key"} />
        <span className="chat-subtitle">{config.model}</span>
        {spend > 0 && <span className="spend">${spend.toFixed(4)}</span>}
        <button className="icon-btn" onClick={newChat} disabled={busy} title="New chat" aria-label="New chat"><IconNewChat /></button>
        <button className="icon-btn" onClick={() => setSettingsOpen((o) => !o)} title="Settings" aria-label="Settings"><IconSettings /></button>
      </div>

      {!isInExcel() && (
        <div className="host-warning">
          Not running inside Excel — sheet tools are unavailable in this preview.
        </div>
      )}

      {settingsOpen && (
        <div className="settings">
          <label className="field">
            <span>OpenRouter API key</span>
            <input
              type="password"
              value={apiKeyDraft}
              onChange={(e) => setApiKeyDraft(e.target.value)}
              onBlur={refreshIfKeyChanged}
              placeholder="sk-or-…"
            />
          </label>
          <label className="field">
            <span>
              Model{" "}
              <span className="field-hint">
                {loadingModels ? "loading…" : `${models.length} tool-capable`}
              </span>
            </span>
            <input
              list="or-models"
              value={modelDraft}
              onChange={(e) => setModelDraft(e.target.value)}
              placeholder="provider/model-id"
            />
            <datalist id="or-models">
              {models.map((m) => (
                <option key={m.id} value={m.id}>{m.name}</option>
              ))}
            </datalist>
          </label>
          {modelsError && (
            <div className="settings-error">
              {modelsError}{" "}
              <button className="link-btn" onClick={() => void refreshModels(apiKeyDraft)}>
                Retry
              </button>
            </div>
          )}
          <p className="settings-note">
            Only models that support tool calling are listed — Holy Sheet drives the sheet through
            tools, so a model without them cannot work. Your key goes straight to OpenRouter; there
            is no server in between.
          </p>
          <div className="settings-actions">
            <button className="btn primary" onClick={applySettings}>Save</button>
            <a href="https://openrouter.ai/settings/keys" target="_blank" rel="noreferrer">Get a key</a>
          </div>
        </div>
      )}

      <div className="chat-scroll" ref={scrollRef}>
        {entries.length === 0 && (
          <div className="empty">
            <p className="empty-title">Holy Sheet</p>
            <p>Your Excel assistant. Ask about the sheet, or have it change something — every write shows up as a diff you approve first.</p>
            <ul>
              <li>What are the columns in this sheet?</li>
              <li>Total sales per region as a live SUMIF</li>
              <li>Which rows have negative amounts?</li>
            </ul>
          </div>
        )}
        {entries.map((e) => {
          switch (e.kind) {
            case "user":
              return editing?.id === e.id ? (
                <div className="bubble user editing" key={e.id}>
                  <textarea
                    className="edit-box"
                    value={editing.draft}
                    autoFocus
                    onChange={(ev) => setEditing({ id: e.id, draft: ev.target.value })}
                    onKeyDown={(ev) => {
                      if (ev.key === "Enter" && !ev.shiftKey) {
                        ev.preventDefault();
                        handleEditSave(e.id, editing.draft);
                      } else if (ev.key === "Escape") {
                        setEditing(null);
                      }
                    }}
                  />
                  <div className="edit-actions">
                    <button className="btn primary" onClick={() => handleEditSave(e.id, editing.draft)}>Save &amp; rerun</button>
                    <button className="btn" onClick={() => setEditing(null)}>Cancel</button>
                  </div>
                </div>
              ) : (
                <div className="bubble user" key={e.id}>
                  <div className="bubble-text">{e.text}</div>
                  {!busy && (
                    <button
                      className="edit-btn"
                      onClick={() => setEditing({ id: e.id, draft: e.text })}
                      title="Edit this message and rerun from here"
                      aria-label="Edit message"
                    >
                      Edit
                    </button>
                  )}
                </div>
              );
            case "assistant":
              return (
                <div className="bubble assistant" key={e.id}>
                  <div className="bubble-text">
                    <Markdown text={e.text} />
                    {e.streaming && <span className="caret" />}
                  </div>
                </div>
              );
            case "tool":
              return (
                <div className={stepClass(e.status)} key={e.id}>
                  <span className="tool-icon">
                    {e.status === "running" ? <IconSpinner /> : e.status === "done" ? <IconCheck /> : <IconAlert />}
                  </span>
                  <span className="tool-label">{stepText(e.label, e.status)}</span>
                  {e.detail && <span className="tool-detail">{e.detail}</span>}
                </div>
              );
            case "write":
              return (
                <WriteDiff
                  key={e.id}
                  entry={e}
                  onAccept={() => void acceptWrite(e.id, e.write)}
                  onReject={() => patch(e.id, (x) => (x.kind === "write" ? { ...x, status: "rejected" } : x))}
                  onRevert={() => void revert(e.id, e.applied)}
                />
              );
            case "format":
              return (
                <FormatCard
                  key={e.id}
                  entry={e}
                  onAccept={() => void acceptFormat(e.id, e.format)}
                  onReject={() => patch(e.id, (x) => (x.kind === "format" ? { ...x, status: "rejected" } : x))}
                  onRevert={() => void revertFormatEntry(e.id, e.applied)}
                />
              );
            case "chart":
              return (
                <ChartCard
                  key={e.id}
                  entry={e}
                  onAccept={() => void acceptChart(e.id, e.chart)}
                  onReject={() => patch(e.id, (x) => (x.kind === "chart" ? { ...x, status: "rejected" } : x))}
                />
              );
            case "sheet-rename":
              return (
                <SheetActionCard
                  key={e.id}
                  note={e.rename.note}
                  status={e.status}
                  error={e.error}
                  acceptLabel="Rename sheet"
                  onAccept={() => void acceptSheetRename(e.id, e.rename)}
                  onReject={() => patch(e.id, (x) => (x.kind === "sheet-rename" ? { ...x, status: "rejected" } : x))}
                />
              );
            case "sheet-delete":
              return (
                <SheetActionCard
                  key={e.id}
                  note={e.del.note}
                  status={e.status}
                  error={e.error}
                  acceptLabel="Delete sheet"
                  onAccept={() => void acceptSheetDelete(e.id, e.del)}
                  onReject={() => patch(e.id, (x) => (x.kind === "sheet-delete" ? { ...x, status: "rejected" } : x))}
                />
              );
            case "note":
              return (
                <NoteCard
                  key={e.id}
                  entry={e}
                  onAccept={() => void acceptNote(e.id, e.note)}
                  onReject={() => patch(e.id, (x) => (x.kind === "note" ? { ...x, status: "rejected" } : x))}
                  onRevert={() => void revertNoteEntry(e.id, e.applied)}
                />
              );
            case "freeze":
              return (
                <FreezeCard
                  key={e.id}
                  entry={e}
                  onAccept={() => void acceptFreeze(e.id, e.freeze)}
                  onReject={() => patch(e.id, (x) => (x.kind === "freeze" ? { ...x, status: "rejected" } : x))}
                  onRevert={() => void revertFreezeEntry(e.id, e.applied)}
                />
              );
            case "hyperlink":
              return (
                <HyperlinkCard
                  key={e.id}
                  entry={e}
                  onAccept={() => void acceptHyperlink(e.id, e.hyperlink)}
                  onReject={() => patch(e.id, (x) => (x.kind === "hyperlink" ? { ...x, status: "rejected" } : x))}
                  onRevert={() => void revertHyperlinkEntry(e.id, e.applied)}
                />
              );
            case "comment":
              return (
                <CommentCard
                  key={e.id}
                  entry={e}
                  onAccept={() => void acceptComment(e.id, e.comment)}
                  onReject={() => patch(e.id, (x) => (x.kind === "comment" ? { ...x, status: "rejected" } : x))}
                  onRevert={() => void revertCommentEntry(e.id, e.applied)}
                />
              );
            case "merge":
              return (
                <MergeRangeCard
                  key={e.id}
                  entry={e}
                  onAccept={() => void acceptMerge(e.id, e.merge)}
                  onReject={() => patch(e.id, (x) => (x.kind === "merge" ? { ...x, status: "rejected" } : x))}
                  onRevert={() => void revertMergeEntry(e.id, e.applied)}
                />
              );
            case "autofilter":
              return (
                <AutoFilterCard
                  key={e.id}
                  entry={e}
                  onAccept={() => void acceptAutoFilter(e.id, e.autofilter)}
                  onReject={() => patch(e.id, (x) => (x.kind === "autofilter" ? { ...x, status: "rejected" } : x))}
                  onRevert={() => void revertAutoFilterEntry(e.id, e.applied)}
                />
              );
            case "data-validation":
              return (
                <DataValidationCard
                  key={e.id}
                  entry={e}
                  onAccept={() => void acceptDataValidation(e.id, e.validation)}
                  onReject={() => patch(e.id, (x) => (x.kind === "data-validation" ? { ...x, status: "rejected" } : x))}
                  onRevert={() => void revertDataValidationEntry(e.id, e.applied)}
                />
              );
            case "error":
              return <div className="bubble error" key={e.id}><div className="bubble-text">{e.text}</div></div>;
          }
        })}
      </div>

      {hasRetryable && (
        <div className="followups">
          <button className="followup" onClick={handleRetry} title="Remove the last exchange and resend it" aria-label="Retry last message">
            Retry last message
          </button>
        </div>
      )}

      {followUps.length > 0 && (
        <div className="followups">
          {followUps.map((fq) => (
            <button
              key={fq}
              className="followup"
              onClick={() => void send(fq)}
              disabled={busy}
              title={fq}
            >
              {fq}
            </button>
          ))}
        </div>
      )}

      <div className="chat-input-wrap">
        <textarea
          className="chat-input"
          value={input}
          onChange={(e) => setInput(e.target.value)}
          onKeyDown={onKeyDown}
          rows={2}
          placeholder={config.apiKey ? "Ask Holy Sheet…" : "Add your OpenRouter key to start"}
        />
        {busy ? (
          <button className="send-btn stop" onClick={stop} title="Stop" aria-label="Stop"><IconStop /></button>
        ) : (
          <button className="send-btn" onClick={() => void send(input)} disabled={!config.apiKey} title="Send" aria-label="Send"><IconSend /></button>
        )}
      </div>
    </div>
  );
}
