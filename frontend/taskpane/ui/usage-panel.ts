import type { ChatHistoryStore } from "./durable-history.js";
import type { UsageSummary } from "../../../protocol/src/index.js";
import type { BridgeClient } from "../bridge-client.js";
import type { StoredMessage, StoredSession } from "./sessions.js";
import { usageCsv } from "./usage.js";

export interface UsagePanelDeps {
  getClient(): BridgeClient;
  getSession(): StoredSession;
  store: ChatHistoryStore;
  persistNow(): void;
  append(message: StoredMessage): HTMLElement;
  elements: { usageExport: HTMLButtonElement };
}

/** The recorded usage of chats: the title the provider's CLI gave the current one, and the CSV export. (The plan limits are in plan-usage.ts.) */
export function setupUsagePanel(deps: UsagePanelDeps) {
  const els = deps.elements;
  const store = deps.store;
  let usageSummary: UsageSummary | undefined;

  /** `shown`: the person opened the usage, so figures a CLI only gives on request are fetched; otherwise only what is already recorded is read. */
  async function refreshUsage(shown = false): Promise<void> {
    const id = deps.getSession().id;
    if (usageSummary?.sessionId !== id) usageSummary = undefined;
    if (!deps.getClient()?.connected) return;
    try {
      const summaries = await deps.getClient().usageSummaries(id, shown);
      if (deps.getSession().id !== id) return;
      usageSummary = summaries[0];
      if (usageSummary?.title) {
        deps.getSession().providerTitle = usageSummary.title;
        deps.getSession().title = usageSummary.title;
        store.save(deps.getSession());
      }
    } catch { /* The title is kept as it was. */ }
  }

  async function exportUsage(): Promise<void> {
    els.usageExport.disabled = true;
    try {
      deps.persistNow();
      const summaries = await deps.getClient().usageSummaries(undefined, true);
      const titles = new Map(store.list().map((item) => [item.id, item.title]));
      const blob = new Blob([usageCsv(summaries, titles)], { type: "text/csv;charset=utf-8" });
      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");
      link.href = url;
      link.download = `excel-partner-usage-${new Date().toISOString().slice(0, 10)}.csv`;
      document.body.append(link);
      link.click();
      link.remove();
      window.setTimeout(() => URL.revokeObjectURL(url), 1000);
    } catch (error) {
      deps.append({ kind: "error", text: `Could not export usage: ${error instanceof Error ? error.message : String(error)}` });
    } finally {
      els.usageExport.disabled = false;
    }
  }

  function rebind(): void {
    usageSummary = undefined;
  }

  return { refreshUsage, exportUsage, rebind };
}
