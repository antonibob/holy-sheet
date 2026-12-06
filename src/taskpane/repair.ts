/**
 * Tool-call validation for error recovery (roadmap #10).
 *
 * A model can emit a tool call that references a tool we do not have, or
 * that is missing required arguments. Before, an unknown name sailed
 * straight into the executor and blew up as a confusing runtime error.
 * Here we check the call against the declared schemas and return a
 * human/model-readable description of the problem, or null when the call
 * is fine. The agent loop uses this to feed a repair prompt back to the
 * model instead of executing garbage.
 */

import { TOOLS, TOOL_NAMES, type ToolCall } from "../model/tools.js";

/** Describe the first problem with a tool call, or null if it is valid. */
export function toolCallProblem(call: ToolCall): string | null {
  if (call.parseError) return call.parseError;

  if (!TOOL_NAMES.includes(call.name)) {
    return `Unknown tool "${call.name || "(empty name)"}". Available tools: ${TOOL_NAMES.join(", ")}.`;
  }

  const schema = TOOLS.find((t) => t.function.name === call.name)!.function;
  for (const req of schema.parameters.required ?? []) {
    if (!(req in call.args) || call.args[req] === undefined) {
      return `Tool "${call.name}" is missing the required argument "${req}".`;
    }
  }
  for (const [key, value] of Object.entries(call.args)) {
    const prop = schema.parameters.properties[key];
    if (!prop) {
      return `Tool "${call.name}" does not accept an argument named "${key}".`;
    }
    const type = (prop as { type?: string }).type;
    if (type && !matchesType(type, value)) {
      return `Tool "${call.name}" argument "${key}" should be a ${type}, got ${describe(value)}.`;
    }
  }
  return null;
}

function matchesType(type: string, value: unknown): boolean {
  switch (type) {
    case "string":
      return typeof value === "string";
    case "integer":
    case "number":
      return typeof value === "number" && (type === "number" || Number.isInteger(value));
    case "boolean":
      return typeof value === "boolean";
    case "array":
      return Array.isArray(value);
    case "object":
      return typeof value === "object" && value !== null && !Array.isArray(value);
    default:
      return true; // Unknown/inline schema: don't over-reject.
  }
}

function describe(value: unknown): string {
  if (value === null) return "null";
  if (Array.isArray(value)) return "an array";
  return `${typeof value} (${JSON.stringify(value)?.slice(0, 60)})`;
}

/**
 * The instruction appended to a malformed-call error result so the model
 * knows the fix is to reissue the call, not to explain the failure.
 */
export const REPAIR_HINT =
  "Reissue this tool call with corrected arguments. Do not apologise and do not describe the error — just call the tool again, correctly.";
