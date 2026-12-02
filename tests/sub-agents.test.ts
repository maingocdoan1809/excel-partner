// @vitest-environment jsdom
import fs from "node:fs";
import { describe, expect, it } from "vitest";
import { ClaudeStreamTranslator } from "../providers/src/claude/adapter.js";
import { AgentDock } from "../frontend/taskpane/ui/agent-dock.js";
import { renderToolCards } from "../frontend/taskpane/ui/tool-view.js";
import type { StoredTool } from "../protocol/src/history.js";

const use = (id: string, name: string, input: unknown, parent: string | null = null) =>
  ({ type: "assistant", parent_tool_use_id: parent, message: { id: `m-${id}`, content: [{ type: "tool_use", id, name, input }] } });
const done = (id: string, text: string, parent: string | null = null, error = false) =>
  ({ type: "user", parent_tool_use_id: parent, message: { content: [{ type: "tool_result", tool_use_id: id, content: text, is_error: error }] } });

describe("Claude sub-agents", () => {
  it("marks the agent call and files its calls under it", () => {
    const t = new ClaudeStreamTranslator("r1");
    expect(t.translate(use("a1", "Task", { description: "Check TC-03" }))).toMatchObject([{ type: "tool_started", callId: "a1", kind: "agent" }]);
    const child = t.translate(use("c1", "mcp__excel__read_range", { range: "A1" }, "a1"));
    expect(child).toMatchObject([{ type: "tool_started", callId: "c1", parentCallId: "a1" }]);
    expect(child[0]).not.toHaveProperty("kind");
    expect(t.translate(done("c1", "ok", "a1"))).toMatchObject([{ type: "tool_finished", callId: "c1", ok: true }]);
    expect(t.translate(done("a1", "All steps passed"))).toMatchObject([{ type: "tool_finished", callId: "a1", summary: "All steps passed" }]);
  });

  it("keeps the agent's own text and reasoning hidden", () => {
    const t = new ClaudeStreamTranslator("r1");
    expect(t.translate({ type: "assistant", parent_tool_use_id: "a1", message: { id: "m", content: [{ type: "text", text: "secret" }, { type: "thinking", thinking: "secret" }] } })).toEqual([]);
  });
});

const tool = (extra: Partial<StoredTool>): StoredTool => ({ name: "t", args: "", state: "running", error: null, ...extra });

describe("sub-agents in the pane", () => {
  it("nests an agent's calls inside its card, also when a saved chat is drawn again", () => {
    const tools = [tool({ id: "a1", agent: true, name: "Task", input: '{"description":"Check TC-03"}' }), tool({ id: "c1", parentId: "a1", name: "read_range" }), tool({ name: "set_cells" })];
    const cards = renderToolCards(tools);
    expect(cards).toHaveLength(2);
    expect(cards[0]!.querySelectorAll(":scope > .tool-call-children > .tool-call")).toHaveLength(1);
    expect(cards[0]!.querySelector(".tool-call-name")!.textContent).toBe("Agent: Check TC-03");
    expect(cards[0]!.querySelector(".tool-call-state")!.textContent).toBe("Running… · 1 tool");
  });

  it("shows the dock only while there are agents, and opens the list on a click", () => {
    document.body.innerHTML = fs.readFileSync("frontend/taskpane/index.html", "utf8").match(/<body[^>]*>([\s\S]*)<\/body>/)![1]!;
    const el = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;
    const dock = new AgentDock({ root: el("agent-dock"), toggle: el<HTMLButtonElement>("agent-dock-toggle"), label: el("agent-dock-label"), list: el("agent-dock-list") });
    dock.render("r1", [tool({ name: "read_range" })]);
    expect(el("agent-dock").hidden).toBe(true);
    const agent = tool({ id: "a1", agent: true, name: "Task", input: '{"description":"Check TC-03"}' });
    dock.render("r1", [agent, tool({ id: "c1", parentId: "a1", name: "read_range" })]);
    expect(el("agent-dock").hidden).toBe(false);
    expect(el("agent-dock-label").textContent).toContain("1 agent running · Check TC-03");
    expect(el("agent-dock-list").hidden).toBe(true);
    el("agent-dock-toggle").click();
    expect(el("agent-dock-list").querySelectorAll(".agent-row")).toHaveLength(1);
    agent.state = "ok";
    dock.render(null, [agent]); // the turn ended: the dock keeps what it shows
    expect(el("agent-dock-label").textContent).toBe("1 agent finished");
    expect(el("agent-dock-list").hidden).toBe(false);
    dock.clear();
    expect(el("agent-dock").hidden).toBe(true);
  });
});

describe("workbook tools made by a sub-agent", () => {
  it("pairs each one with the agent that called it, in call order, and leaves the main agent's calls alone", async () => {
    const { rememberDocToolParent, takeDocToolParent, forgetDocToolParents } = await import("../frontend/taskpane/chat/state.js");
    rememberDocToolParent("read_range", "a1");
    rememberDocToolParent("read_range", null);
    rememberDocToolParent("read_range", "a2");
    expect([takeDocToolParent("read_range"), takeDocToolParent("read_range"), takeDocToolParent("read_range"), takeDocToolParent("read_range")]).toEqual(["a1", undefined, "a2", undefined]);
    rememberDocToolParent("set_cells", "a1");
    forgetDocToolParents();
    expect(takeDocToolParent("set_cells")).toBeUndefined();
  });
});
