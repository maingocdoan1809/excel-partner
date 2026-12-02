import type { HostId } from "../../../protocol/src/index.js";
import type { HostAdapter } from "../host/types.js";
import { wpsApp, wpsDocument } from "./api.js";
import { wpsExcelHost } from "./excel/host.js";

const APPS: Record<HostId, { app: string; noun: string }> = {
  excel: { app: "WPS Spreadsheets", noun: "workbook" },
  word: { app: "WPS Writer", noun: "document" },
  powerpoint: { app: "WPS Presentation", noun: "presentation" },
};

/**
 * Writer and Presentation open the chat but have no document tools yet: the model is offered none, so it never
 * calls one. A host that gains tools replaces its entry here.
 */
function chatOnlyHost(id: HostId): HostAdapter {
  return {
    id,
    ...APPS[id],
    writeTools: new Set(),
    tools: [],
    execute: async () => ({ ok: false, error: { code: "unsupported", message: `${APPS[id].app} has no document tools in Office Partner yet.` } }),
    readName: async () => { try { return String(wpsDocument(id, wpsApp())?.Name ?? "") || null; } catch { return null; } },
    readSelectionLabel: async () => ({ label: "Selection", title: "Selection in the open file" }),
    hasSheets: false,
  };
}

const HOSTS: Record<HostId, HostAdapter> = { excel: wpsExcelHost, word: chatOnlyHost("word"), powerpoint: chatOnlyHost("powerpoint") };

/** The adapter of one application when it runs in WPS. */
export function wpsHostFor(id: HostId): HostAdapter {
  return HOSTS[id];
}
