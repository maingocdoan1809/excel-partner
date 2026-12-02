import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import type { ProviderEvent } from "../protocol/src/index.js";

const rpc = vi.hoisted(() => ({ options: null as any }));
vi.mock("../providers/src/jsonrpc.js", () => ({ JsonRpcPeer: class {
  alive = true;
  stderrTail = [];
  constructor(options: any) { rpc.options = options; }
  async request(method: string) {
    if (method === "thread/start") return { thread: { id: "native-thread" } };
    if (method === "thread/read") return { thread: {} };
    if (method === "turn/start") return { turn: { id: "native-turn", status: "inProgress" } };
    return {};
  }
  notify() {}
  onExit() {}
  async close() {}
} }));
import { CodexAdapter } from "../providers/src/codex/adapter.js";
let adapter: CodexAdapter;
beforeEach(() => { adapter = new CodexAdapter({ bridgeUrl: "", mcp: { command: "", args: [] }, logger: { debug() {}, warn() {} } }); });
afterEach(async () => { await adapter.dispose(); });

const note = (method: string, params: Record<string, unknown>) => rpc.options.onNotification(method, params);
const activity = (kind: string, id: string) => ({ type: "subAgentActivity", id, kind, agentThreadId: "child", agentPath: "/root/pong", model: kind === "started" ? "m" : null, reasoningEffort: null });
const wait = (id: string) => ({ type: "collabAgentToolCall", id, tool: "wait", status: "completed", senderThreadId: "native-thread", receiverThreadIds: [], prompt: null, model: null, reasoningEffort: null, agentsStates: {} });

describe("Codex sub-agents", () => {
  it("shows a spawned agent, its calls and its end", async () => {
    const id = await adapter.startSession({ workbookConnectionId: "workbook", sessionId: "bridge", signal: new AbortController().signal,
      mcp: { command: "node", args: [], env: {}, bridgeUrl: "", sessionId: "", token: "" } } as any);
    const iterator = adapter.sendTurn({ providerSessionId: id, requestId: "r", prompt: "go", selection: null, signal: new AbortController().signal })[Symbol.asyncIterator]();
    const seen: ProviderEvent[] = [];
    const reader = (async () => { for (;;) { const next = await iterator.next(); if (next.done) return; seen.push(next.value); } })();
    await new Promise(resolve => setTimeout(resolve, 0));
    note("item/started", { threadId: "native-thread", item: activity("started", "spawn1") });
    note("item/completed", { threadId: "native-thread", item: activity("started", "spawn1") });
    note("item/started", { threadId: "child", item: { type: "mcpToolCall", id: "c1", tool: "read_range", arguments: {} } });
    note("item/started", { threadId: "stranger", item: { type: "mcpToolCall", id: "x1", tool: "read_range", arguments: {} } });
    note("item/completed", { threadId: "child", item: { type: "mcpToolCall", id: "c1", tool: "read_range", status: "completed" } });
    note("item/completed", { threadId: "child", item: { type: "agentMessage", id: "m1", text: "PONG" } });
    note("item/completed", { threadId: "native-thread", item: activity("completed", "done1") });
    note("item/completed", { threadId: "native-thread", item: activity("completed", "done2") });
    note("item/completed", { threadId: "native-thread", item: wait("wait1") });
    note("turn/completed", { threadId: "native-thread", turn: { id: "native-turn", status: "completed" } });
    await reader;
    const calls = seen.filter(event => event.type === "tool_started" || event.type === "tool_finished");
    expect(calls).toMatchObject([
      { type: "tool_started", callId: "spawn1", tool: "spawn_agent", kind: "agent", args: { description: "pong" } },
      { type: "tool_started", callId: "c1", parentCallId: "spawn1" },
      { type: "tool_finished", callId: "c1" },
      { type: "tool_finished", callId: "spawn1", ok: true, summary: "PONG" },
      { type: "tool_finished", callId: "wait1", tool: "wait" },
    ]);
    expect(calls.filter(event => event.type === "tool_finished" && event.callId === "spawn1")).toHaveLength(1);
  });
});
