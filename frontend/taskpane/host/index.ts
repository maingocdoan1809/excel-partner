import type { HostId, RuntimeId } from "../../../protocol/src/index.js";
import { wpsHostFor } from "../wps/hosts.js";
import { detectHost } from "./detect.js";
import { excelHost } from "./excel.js";
import { powerpointHost } from "./powerpoint.js";
import { activeRuntime } from "./runtime.js";
import type { HostAdapter } from "./types.js";
import { wordHost } from "./word.js";

export { detectHost } from "./detect.js";
export { activeRuntime } from "./runtime.js";
export type { HostAdapter } from "./types.js";

const OFFICE_HOSTS: Record<HostId, HostAdapter> = { excel: excelHost, word: wordHost, powerpoint: powerpointHost };

export function hostAdapterFor(id: HostId, runtime: RuntimeId = "office"): HostAdapter {
  return runtime === "wps" ? wpsHostFor(id) : OFFICE_HOSTS[id];
}

let current: HostAdapter | null = null;

/** Fix the host from what the runtime reported at ready (the page is ready then, so the answer cannot change). */
export function initHost(reported?: string | null): HostAdapter {
  const id: HostId | null = reported === "Excel" ? "excel" : reported === "Word" ? "word" : reported === "PowerPoint" ? "powerpoint" : null;
  current = hostAdapterFor(id ?? detectHost(), activeRuntime().id);
  return current;
}

/** The adapter of the application this pane runs in. Before `initHost` it is worked out each time, never remembered. */
export function activeHost(): HostAdapter {
  return current ?? hostAdapterFor(detectHost(), activeRuntime().id);
}
