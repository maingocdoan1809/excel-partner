import type { PlanUsage, ProviderId } from "../../../protocol/src/index.js";
import type { BridgeClient } from "../bridge-client.js";

export interface PlanUsageDeps {
  getClient(): BridgeClient;
  getProvider(): ProviderId;
  /** Whether the provider's CLI reports plan limits at all. */
  supported(): boolean;
  container: HTMLElement;
}

/** "Resets in 3h 12m", "Resets in 4d 2h", or the date when it is over a week away; the exact time is the tooltip. */
export function formatReset(resetsAt: number, now = Date.now()): string {
  const minutes = Math.round((resetsAt - now) / 60_000);
  if (minutes <= 0) return "Resets now";
  if (minutes < 60) return `Resets in ${minutes}m`;
  const hours = Math.floor(minutes / 60);
  if (hours < 48) return `Resets in ${hours}h ${minutes % 60}m`;
  const days = Math.floor(hours / 24);
  return days < 8 ? `Resets in ${days}d ${hours % 24}h` : `Resets ${new Date(resetsAt).toLocaleDateString(undefined, { month: "short", day: "numeric" })}`;
}

function text(tag: string, className: string, value: string): HTMLElement {
  const node = document.createElement(tag);
  node.className = className;
  node.textContent = value;
  return node;
}

/** One block per limit: its name and percent, a bar, and when it renews. */
export function renderPlanUsage(container: HTMLElement, usage: PlanUsage, now = Date.now()): void {
  const nodes: HTMLElement[] = [];
  if (usage.plan) nodes.push(text("p", "usage-plan-name", `${usage.plan} plan`));
  for (const item of usage.windows) {
    const percent = Math.round(item.usedPercent);
    const row = document.createElement("div");
    row.className = "usage-window";
    row.dataset.level = percent >= 95 ? "high" : percent >= 80 ? "warn" : "ok";
    const head = document.createElement("div");
    head.className = "usage-window-head";
    head.append(text("span", "usage-window-label", item.label), text("span", "usage-window-percent", `${percent}% used`));
    const bar = document.createElement("div");
    bar.className = "usage-bar";
    bar.setAttribute("role", "progressbar");
    bar.setAttribute("aria-label", item.label);
    bar.setAttribute("aria-valuemin", "0");
    bar.setAttribute("aria-valuemax", "100");
    bar.setAttribute("aria-valuenow", String(percent));
    const fill = document.createElement("span");
    fill.style.width = `${Math.max(0, Math.min(100, item.usedPercent))}%`;
    bar.append(fill);
    row.append(head, bar);
    const notes = [item.detail, item.resetsAt !== null ? formatReset(item.resetsAt, now) : undefined].filter(Boolean).join(" · ");
    if (notes) {
      const line = text("div", "usage-window-note", notes);
      if (item.resetsAt !== null) line.title = new Date(item.resetsAt).toLocaleString();
      row.append(line);
    }
    nodes.push(row);
  }
  container.replaceChildren(...nodes);
}

/** The plan limits shown when the usage popover opens; the bridge caches them for a minute. */
export function setupPlanUsage(deps: PlanUsageDeps) {
  let request = 0;
  const say = (message: string) => deps.container.replaceChildren(text("p", "usage-plan-message", message));

  async function show(): Promise<void> {
    const mine = ++request;
    if (!deps.supported()) return say("This provider does not report plan limits.");
    if (!deps.getClient()?.connected) return say("Not connected to the bridge.");
    say("Loading plan limits…");
    try {
      const usage = await deps.getClient().planUsage(deps.getProvider());
      if (mine !== request) return;
      if (usage) renderPlanUsage(deps.container, usage);
      else say("No plan limits reported. Sign in with a subscription account to see them.");
    } catch {
      if (mine === request) say("Could not read the plan limits.");
    }
  }
  return { show };
}
