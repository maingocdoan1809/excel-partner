import type { HostId, RuntimeId } from "../../../protocol/src/index.js";
import { officeRuntime } from "./office-runtime.js";
import { wpsRuntime } from "../wps/runtime.js";

/** What the host application reports about its theme. */
export interface HostTheme { isDarkTheme?: boolean; bodyBackgroundColor?: string }

/**
 * What the task pane needs from the application family it runs in (Microsoft Office or WPS Office), apart from the open file itself
 * (that is `HostAdapter`). Everything that differs between the two sits behind this, so the pane never names `Office` or WPS.
 */
export interface HostRuntime {
  readonly id: RuntimeId;
  /** Calls `callback` once the page can talk to the application. `host` is the application's own name for itself, or null when it does not say. */
  whenReady(callback: (host: string | null) => void): void;
  /** Which application this page runs in. A page with nothing behind it (a browser tab) is Excel. */
  detectHost(): HostId;
  readonly platform: string | null;
  readonly locale: string | null;
  /** The open file's location when the application already reports it; "" when it is not saved or not known yet. */
  documentUrl(): string;
  /** Same, asking the application when `documentUrl` has nothing. */
  fetchDocumentUrl(): Promise<string>;
  /** `handler` runs whenever the selection in the open file changes. */
  onSelectionChanged(handler: () => void): void;
  openBrowserWindow(url: string): void;
  theme(): HostTheme | undefined;
  /** What `host` needs that this version of the application lacks (for example "ExcelApi 1.9"), or null when it has everything. */
  baselineProblem(host: HostId): string | null;
}

const RUNTIMES: Record<RuntimeId, HostRuntime> = { office: officeRuntime, wps: wpsRuntime };

/** WPS pages are the ones with its `Application` object and no Office.js (the bridge leaves office.js out of the WPS page). */
export function detectRuntime(): RuntimeId {
  if (typeof Office !== "undefined") return "office";
  return typeof (globalThis as { Application?: unknown }).Application === "object" ? "wps" : "office";
}

export function runtimeFor(id: RuntimeId): HostRuntime {
  return RUNTIMES[id];
}

/** The runtime of this page. Worked out each time: it cannot change, and tests swap the globals it looks at. */
export function activeRuntime(): HostRuntime {
  return RUNTIMES[detectRuntime()];
}
