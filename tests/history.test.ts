import { describe, expect, it } from "vitest";
import type { ChatMessage } from "../src/model/client.js";
import {
  restorableTurns,
  trimToLastUserExchange,
  restoreConversation,
  serializeConversation,
  truncateToUserTurn,
} from "../src/taskpane/history.js";

const user = (content: string): ChatMessage => ({ role: "user", content });
const assistant = (content: string): ChatMessage => ({ role: "assistant", content });

describe("restorableTurns", () => {
  it("keeps user and assistant text turns in order", () => {
    const turns = restorableTurns([user("hi"), assistant("hello"), user("bye")]);
    expect(turns).toEqual([user("hi"), assistant("hello"), user("bye")]);
  });

  it("strips the system prompt, tool replies and tool-calling assistant turns", () => {
    const messages: ChatMessage[] = [
      { role: "system", content: "sys" },
      user("sum it"),
      { role: "assistant", content: "", toolCalls: [{ id: "t1", name: "read_range", args: {} }] },
      { role: "tool", toolCallId: "t1", content: "{}" },
      assistant("total is 5"),
    ];
    expect(restorableTurns(messages)).toEqual([user("sum it"), assistant("total is 5")]);
  });

  it("drops blank assistant turns", () => {
    expect(restorableTurns([assistant("   ")])).toEqual([]);
  });
});

describe("serializeConversation / restoreConversation", () => {
  it("round-trips user and assistant turns", () => {
    const messages: ChatMessage[] = [
      { role: "system", content: "sys" },
      user("what is in A1?"),
      assistant("The value 42."),
    ];
    const raw = serializeConversation(messages);
    expect(raw).not.toBeNull();
    expect(restoreConversation(raw)).toEqual([user("what is in A1?"), assistant("The value 42.")]);
  });

  it("returns null when there is nothing restorable", () => {
    expect(serializeConversation([{ role: "system", content: "sys" }])).toBeNull();
  });

  it("returns null for junk input instead of throwing", () => {
    expect(restoreConversation(null)).toBeNull();
    expect(restoreConversation(undefined)).toBeNull();
    expect(restoreConversation("")).toBeNull();
    expect(restoreConversation("not json {")).toBeNull();
    expect(restoreConversation("42")).toBeNull();
    expect(restoreConversation('{"role":"user"}')).toBeNull();
  });

  it("rejects arrays containing invalid entries — corrupt storage degrades to fresh", () => {
    expect(restoreConversation('[{"role":"tool","content":"{}"}]')).toBeNull();
    expect(restoreConversation('[{"role":"user","content":5}]')).toBeNull();
    expect(restoreConversation('["hi"]')).toBeNull();
    expect(restoreConversation('[{"role":"user","content":""}]')).toBeNull(); // blank = skipped, array left empty
    expect(restoreConversation('[{"role":"user","content":""},{"role":"assistant","content":"hi"}]'))
      .toEqual([assistant("hi")]);
  });

  it("returns null for an empty restored array", () => {
    expect(restoreConversation("[]")).toBeNull();
  });
});

describe("trimToLastUserExchange", () => {
  it("drops the last exchange, keeping everything before the final user turn", () => {
    const messages: ChatMessage[] = [
      user("first"),
      assistant("ok"),
      user("second"),
      assistant("bad answer"),
    ];
    const { trimmed, lastUser } = trimToLastUserExchange(messages);
    expect(trimmed).toEqual([user("first"), assistant("ok")]);
    expect(lastUser).toEqual(user("second"));
  });

  it("strips tool plumbing that followed the last user turn", () => {
    const messages: ChatMessage[] = [
      user("sum A1:B2"),
      { role: "assistant", content: "", toolCalls: [{ id: "t1", name: "read_range", args: {} }] },
      { role: "tool", toolCallId: "t1", content: "{}" },
      assistant("total is 5"),
    ];
    const { trimmed, lastUser } = trimToLastUserExchange(messages);
    expect(trimmed).toEqual([]);
    expect(lastUser).toEqual(user("sum A1:B2"));
  });

  it("returns null lastUser and leaves the transcript unchanged when there is no user turn", () => {
    const messages: ChatMessage[] = [assistant("hello"), { role: "system", content: "sys" }];
    const { trimmed, lastUser } = trimToLastUserExchange(messages);
    expect(trimmed).toEqual(messages);
    expect(lastUser).toBeNull();
  });

  it("handles an empty transcript", () => {
    const { trimmed, lastUser } = trimToLastUserExchange([]);
    expect(trimmed).toEqual([]);
    expect(lastUser).toBeNull();
  });

  it("returns a copy of the user message, not a reference into the transcript", () => {
    const messages: ChatMessage[] = [user("retry me"), assistant("no")];
    const { lastUser } = trimToLastUserExchange(messages);
    expect(lastUser).toEqual(user("retry me"));
    expect(lastUser).not.toBe(messages[0]);
  });
});

describe("truncateToUserTurn", () => {
  it("drops everything from the nth user turn onward", () => {
    const messages: ChatMessage[] = [
      user("first"),
      assistant("answer one"),
      user("second"),
      assistant("answer two"),
    ];
    expect(truncateToUserTurn(messages, 0)).toEqual([]);
    expect(truncateToUserTurn(messages, 1)).toEqual([user("first"), assistant("answer one")]);
  });

  it("strips tool plumbing that followed the edited turn", () => {
    const messages: ChatMessage[] = [
      user("keep me"),
      assistant("kept"),
      user("edit me"),
      { role: "assistant", content: "", toolCalls: [{ id: "t2", name: "read_range", args: {} }] },
      { role: "tool", toolCallId: "t2", content: "{}" },
      assistant("stale answer"),
    ];
    expect(truncateToUserTurn(messages, 1)).toEqual([user("keep me"), assistant("kept")]);
  });

  it("returns null for out-of-range or invalid occurrences", () => {
    const messages: ChatMessage[] = [user("only"), assistant("hi")];
    expect(truncateToUserTurn(messages, 1)).toBeNull();
    expect(truncateToUserTurn(messages, -1)).toBeNull();
    expect(truncateToUserTurn(messages, 1.5)).toBeNull();
    expect(truncateToUserTurn([], 0)).toBeNull();
  });

  it("does not mutate the input transcript", () => {
    const messages: ChatMessage[] = [user("a"), assistant("b"), user("c")];
    truncateToUserTurn(messages, 1);
    expect(messages).toHaveLength(3);
  });
});
