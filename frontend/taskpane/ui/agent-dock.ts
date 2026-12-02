/// <reference lib="dom" />
import type { StoredTool } from "./sessions.js";
import { toolLabel } from "./tool-view.js";

export interface AgentDockElements {
  root: HTMLElement;
  toggle: HTMLButtonElement;
  label: HTMLElement;
  list: HTMLElement;
}

const clock = (ms: number): string => {
  const seconds = Math.max(0, Math.round(ms / 1000));
  return seconds < 60 ? `${seconds}s` : `${Math.floor(seconds / 60)}m ${String(seconds % 60).padStart(2, "0")}s`;
};

/**
 * The sub-agents of the running turn, above the message box. One line says how many are running and what they do now;
 * a click opens the list, and a click on an agent shows its task, its calls and what it reported.
 * It only draws the tools of the turn (`StoredTool`s that carry `agent` and `parentId`), so it holds no state of its own about them.
 */
export class AgentDock {
  private requestId: string | null = null;
  private open = false;
  private readonly expanded = new Set<string>();
  private readonly started = new WeakMap<StoredTool, number>();
  private readonly ended = new WeakMap<StoredTool, number>();
  private tools: readonly StoredTool[] = [];
  private timer: ReturnType<typeof setInterval> | undefined;

  constructor(private readonly els: AgentDockElements) {
    els.toggle.addEventListener("click", () => { this.open = !this.open; this.draw(); });
  }

  /** Draw the agents among `tools`. A different request than the last starts the dock afresh; no request (the turn just ended) keeps what is shown. */
  render(requestId: string | null, tools: readonly StoredTool[]): void {
    if (requestId && requestId !== this.requestId) { this.requestId = requestId; this.open = false; this.expanded.clear(); }
    this.tools = tools;
    const now = Date.now();
    for (const tool of tools) {
      if (!this.started.has(tool)) this.started.set(tool, now);
      if (tool.state !== "running" && !this.ended.has(tool)) this.ended.set(tool, now);
    }
    this.draw();
  }

  clear(): void {
    this.requestId = null; this.tools = []; this.open = false; this.expanded.clear();
    this.draw();
  }

  private draw(): void {
    const { root, toggle, label, list } = this.els;
    const agents = this.tools.filter(tool => tool.agent);
    root.hidden = agents.length === 0;
    if (!agents.length) { this.stopTimer(); list.replaceChildren(); return; }
    const running = agents.filter(tool => tool.state === "running");
    if (running.length) {
      const doing = [...this.tools].reverse().find(tool => !tool.agent && tool.state === "running" && running.some(agent => agent.id === tool.parentId));
      label.textContent = `${running.length} agent${running.length === 1 ? "" : "s"} running · ${toolLabel(running[0]!).replace(/^Agent: /, "")}${doing ? ` · ${toolLabel(doing)}` : ""}`;
      this.startTimer();
    } else {
      const failed = agents.filter(tool => tool.state === "error").length;
      label.textContent = `${agents.length} agent${agents.length === 1 ? "" : "s"} finished${failed ? ` · ${failed} failed` : ""}`;
      this.stopTimer();
    }
    root.dataset.state = running.length ? "running" : "done";
    toggle.setAttribute("aria-expanded", String(this.open));
    list.hidden = !this.open;
    if (!this.open) { list.replaceChildren(); return; }
    list.replaceChildren(...agents.map(agent => this.row(agent)));
  }

  private row(agent: StoredTool): HTMLElement {
    const id = agent.id ?? "";
    const row = document.createElement("div");
    row.className = "agent-row"; row.dataset.state = agent.state;
    const head = document.createElement("button");
    head.type = "button"; head.className = "agent-row-head";
    head.setAttribute("aria-expanded", String(this.expanded.has(id)));
    const dot = document.createElement("span"); dot.className = "agent-dot"; dot.setAttribute("aria-hidden", "true");
    const name = document.createElement("span"); name.className = "agent-name"; name.textContent = toolLabel(agent).replace(/^Agent: /, "");
    const calls = this.tools.filter(tool => tool.parentId === id);
    const status = document.createElement("span"); status.className = "agent-status";
    const end = this.ended.get(agent) ?? Date.now();
    status.textContent = `${agent.state === "running" ? "Running" : agent.state === "error" ? "Failed" : "Done"} · ${calls.length} tool${calls.length === 1 ? "" : "s"} · ${clock(end - (this.started.get(agent) ?? end))}`;
    head.append(dot, name, status);
    head.addEventListener("click", () => { if (!this.expanded.delete(id)) this.expanded.add(id); this.draw(); });
    row.append(head);
    if (this.expanded.has(id)) {
      const body = document.createElement("div"); body.className = "agent-body";
      const section = (title: string, text: string) => {
        if (!text) return;
        const heading = document.createElement("div"); heading.className = "agent-label"; heading.textContent = title;
        const pre = document.createElement("pre"); pre.textContent = text;
        body.append(heading, pre);
      };
      section("Task", agent.input || agent.args);
      if (calls.length) {
        const heading = document.createElement("div"); heading.className = "agent-label"; heading.textContent = "Calls";
        const items = document.createElement("ul"); items.className = "agent-calls";
        for (const call of calls) {
          const item = document.createElement("li"); item.dataset.state = call.state;
          item.textContent = `${call.state === "running" ? "●" : call.state === "error" ? "✕" : "✓"} ${toolLabel(call)}`;
          items.append(item);
        }
        body.append(heading, items);
      }
      section(agent.error ? "Error" : "Result", agent.error ?? agent.result ?? "");
      row.append(body);
    }
    return row;
  }

  private startTimer(): void { this.timer ??= setInterval(() => this.draw(), 1000); }
  private stopTimer(): void { if (this.timer) { clearInterval(this.timer); this.timer = undefined; } }
}
