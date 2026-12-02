import type { HostId } from "../../../protocol/src/index.js";
import { HOST_BASELINE, isSupported } from "./requirements.js";
import type { HostRuntime } from "./runtime.js";

/**
 * Which Office application this task pane runs in. `Office.context.host` is the source; the requirement sets are only
 * a fallback for when it is missing. A page opened in a plain browser tab has neither: it is treated as Excel.
 */
function detectOfficeHost(): HostId {
  if (typeof Office === "undefined") return "excel";
  const reported = (Office.context as { host?: unknown } | undefined)?.host as string | undefined;
  if (reported === "Excel") return "excel";
  if (reported === "Word") return "word";
  if (reported === "PowerPoint") return "powerpoint";
  try {
    const requirements = Office.context?.requirements;
    if (requirements?.isSetSupported("ExcelApi", "1.1")) return "excel";
    if (requirements?.isSetSupported("WordApi", "1.1")) return "word";
    if (requirements?.isSetSupported("PowerPointApi", "1.1")) return "powerpoint";
  } catch { /* no Office behind this page */ }
  return "excel";
}

let remembered = "";

export const officeRuntime: HostRuntime = {
  id: "office",
  whenReady: (callback) => { Office.onReady((info) => callback(String(info.host))); },
  detectHost: detectOfficeHost,
  get platform() { return Office.context?.platform ? String(Office.context.platform) : null; },
  get locale() { return Office.context?.displayLanguage ?? null; },
  documentUrl() {
    try { return Office.context.document.url || remembered; } catch { return remembered; }
  },
  fetchDocumentUrl() {
    const direct = officeRuntime.documentUrl();
    if (direct) return Promise.resolve(direct);
    return new Promise((resolve) => {
      const timer = window.setTimeout(() => resolve(""), 2500);
      try {
        Office.context.document.getFilePropertiesAsync((result) => {
          window.clearTimeout(timer);
          remembered = result.status === Office.AsyncResultStatus.Succeeded ? result.value.url ?? "" : "";
          resolve(remembered);
        });
      } catch { window.clearTimeout(timer); resolve(""); }
    });
  },
  onSelectionChanged: (handler) => { Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, handler); },
  openBrowserWindow: (url) => { Office.context.ui.openBrowserWindow(url); },
  theme() {
    try { return Office.context.officeTheme; } catch { return undefined; }
  },
  baselineProblem(host) {
    const [set, version] = HOST_BASELINE[host];
    return isSupported([set, version]) ? null : `${set} ${version}`;
  },
};
