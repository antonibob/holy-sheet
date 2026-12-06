/**
 * Cost/latency controls (roadmap #11): smaller-model routing for tool-call
 * iterations. Prompt caching lives in client.ts (applyPromptCache); this
 * module decides which model each agent step should use.
 */

import type { ChatMessage, ClientConfig } from "./client.js";

/**
 * Pick the config for one agent step.
 *
 * Continuation steps — everything after a tool result, where the message list
 * ends with tool output and no fresh user text — are mechanical: the model is
 * following tool schemas, not interpreting the request. When the user opts in
 * (enableToolModelRouting + toolModel), those steps run on the cheaper model.
 * The first step of a run, and any step that follows new user text, always
 * stays on the user's chosen model.
 */
export function resolveStepConfig(cfg: ClientConfig, messages: ChatMessage[]): ClientConfig {
  if (!cfg.enableToolModelRouting || !cfg.toolModel) return cfg;
  const last = messages[messages.length - 1];
  if (!last || last.role !== "tool") return cfg;
  return { ...cfg, model: cfg.toolModel };
}
