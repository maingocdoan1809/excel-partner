import type { HostId } from "../../../protocol/src/index.js";
import type { HostRuntime } from "../host/runtime.js";
import { attempt, wpsApp, wpsDocumentKey, wpsHost, wpsPaneDocument } from "./api.js";

const HOST_NAMES: Record<HostId, string> = { excel: "Excel", word: "Word", powerpoint: "PowerPoint" };

/** The event WPS raises when the selection changes: per application, not per window. */
const SELECTION_EVENTS: Record<HostId, string> = { excel: "SheetSelectionChange", word: "WindowSelectionChange", powerpoint: "WindowSelectionChange" };

export const wpsRuntime: HostRuntime = {
  id: "wps",
  // `Application` exists as soon as the page does, so there is nothing to wait for; the callback still runs after the caller returns.
  whenReady(callback) {
    const host = wpsHost();
    const params = new URLSearchParams(window.location.hash.slice(1));
    const key = params.get("wpsDocument");
    if (key) wpsPaneDocument.bind(host, key, (renamed) => {
      params.set("wpsDocument", renamed);
      attempt(() => window.history.replaceState(window.history.state, "", `#${params}`), undefined);
    });
    window.setTimeout(() => callback(HOST_NAMES[host]), 0);
  },
  detectHost: () => wpsHost(),
  get platform() { return `WPS ${String(wpsApp()?.Build ?? "")}`.trim(); },
  get locale() { return navigator.language || null; },
  documentUrl() {
    // An unsaved file has only a name there, which would give every unsaved file the same history; Office reports "" for those.
    const path = attempt(() => wpsDocumentKey(wpsPaneDocument.document(wpsHost())), "");
    return /[\\/]/.test(path) ? path : "";
  },
  fetchDocumentUrl() { return Promise.resolve(wpsRuntime.documentUrl()); },
  onSelectionChanged(handler) {
    try { wpsApp().ApiEvent.AddApiEventListener(SELECTION_EVENTS[wpsHost()], handler); } catch (error) { console.warn("WPS selection event not available", error); }
  },
  openBrowserWindow(url) {
    try { wpsApp().OAAssist.ShellExecute(url); } catch { window.open(url, "_blank"); }
  },
  // WPS reports no theme to the page; the browser's colour scheme decides.
  theme: () => undefined,
  // WPS has no API sets to check: what a tool needs is found out when it runs.
  baselineProblem: () => null,
};
