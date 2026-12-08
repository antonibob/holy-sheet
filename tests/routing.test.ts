import { describe, expect, it } from "vitest";
import { applyPromptCache } from "../src/model/client.js";
import type { ChatMessage, ClientConfig } from "../src/model/client.js";
import { resolveStepConfig } from "../src/model/routing.js";

const cfg = (over: Partial<ClientConfig> = {}): ClientConfig => ({
  apiKey: "test-key",
  model: "provider/main-model",
  ...over,
});

describe("resolveStepConfig (roadmap #11 model routing)", () => {
  it("keeps the user's model when routing is off", () => {
    const c = cfg({ toolModel: "provider/cheap", enableToolModelRouting: false });
    const msgs: ChatMessage[] = [{ role: "tool", content: "42" }];
    expect(resolveStepConfig(c, msgs).model).toBe("provider/main-model");
  });

  it("routes continuation steps when routing is on", () => {
    const c = cfg({ toolModel: "provider/cheap", enableToolModelRouting: true });
    const msgs: ChatMessage[] = [{ role: "tool", content: "42" }];
    expect(resolveStepConfig(c, msgs).model).toBe("provider/cheap");
  });

  it("keeps the user's model when no toolModel is configured", () => {
    const c = cfg({ enableToolModelRouting: true });
    const msgs: ChatMessage[] = [{ role: "tool", content: "42" }];
    expect(resolveStepConfig(c, msgs).model).toBe("provider/main-model");
  });

  it("routes continuation steps (last message is a tool result) to the cheap model", () => {
    const c = cfg({ toolModel: "provider/cheap", enableToolModelRouting: true });
    const msgs: ChatMessage[] = [
      { role: "user", content: "sum column A" },
      { role: "assistant", content: "", toolCalls: [] },
      { role: "tool", content: "42", toolCallId: "t1" },
    ];
    expect(resolveStepConfig(c, msgs).model).toBe("provider/cheap");
  });

  it("keeps the first step of a run on the user's model", () => {
    const c = cfg({ toolModel: "provider/cheap", enableToolModelRouting: true });
    const msgs: ChatMessage[] = [{ role: "user", content: "sum column A" }];
    expect(resolveStepConfig(c, msgs).model).toBe("provider/main-model");
  });

  it("does not mutate the original config", () => {
    const c = cfg({ toolModel: "provider/cheap", enableToolModelRouting: true });
    const msgs: ChatMessage[] = [{ role: "tool", content: "42" }];
    resolveStepConfig(c, msgs);
    expect(c.model).toBe("provider/main-model");
  });
});

describe("applyPromptCache (roadmap #11 prompt caching)", () => {
  it("marks only the system prompt as cacheable", () => {
    const msgs: ChatMessage[] = [
      { role: "system", content: "You are Holy Sheet..." },
      { role: "user", content: "hi" },
      { role: "tool", content: "42", toolCallId: "t1" },
    ];
    const out = applyPromptCache(msgs);
    expect(out[0]!.cacheControl).toEqual({ type: "ephemeral" });
    expect(out[1]!.cacheControl).toBeUndefined();
    expect(out[2]!.cacheControl).toBeUndefined();
    // Inputs untouched.
    expect(msgs[0]!.cacheControl).toBeUndefined();
  });
});
