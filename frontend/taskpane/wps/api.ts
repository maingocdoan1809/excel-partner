import type { HostId } from "../../../protocol/src/index.js";

/**
 * WPS Office exposes `window.Application`, a VBA-like object model with no type definitions. This file is the one place that
 * names that global; the rest of the WPS code goes through these helpers and the typed wrappers built on them.
 */
// eslint-disable-next-line @typescript-eslint/no-explicit-any
export type WpsObject = any;

/** A read WPS may refuse (a property the open file's kind lacks, an object that is gone): the fallback stands in for it. */
export function attempt<T>(read: () => T, fallback: T): T {
  try { return read(); } catch { return fallback; }
}

export function wpsApp(): WpsObject {
  return (globalThis as { Application?: WpsObject }).Application;
}

/** The application WPS is running as: it reports itself under Microsoft's product names ("Microsoft Excel", ...). */
export function wpsHost(app: WpsObject = wpsApp()): HostId {
  const known = hostOf.get(app);
  if (known) return known;
  const name = String(app?.Name ?? "");
  const host: HostId = /word|writer|^wps$/i.test(name) ? "word" : /power\s*point|presentation|^wpp$/i.test(name) ? "powerpoint" : "excel";
  if (app && typeof app === "object") hostOf.set(app, host); // the application's name never changes, and each read crosses into WPS
  return host;
}

const hostOf = new WeakMap<object, HostId>();

/** WPS names the open file in a different object per application. */
export function activeWpsDocument(host: HostId, app: WpsObject = wpsApp()): WpsObject {
  return host === "word" ? app.ActiveDocument : host === "powerpoint" ? app.ActivePresentation : app.ActiveWorkbook;
}

const DOCUMENT_COLLECTION: Record<HostId, string> = { excel: "Workbooks", word: "Documents", powerpoint: "Presentations" };

export function wpsDocumentKey(document: WpsObject): string {
  return attempt(() => String(document?.FullName || document?.Name || ""), "");
}

/** Take a snapshot of the open files. A failed read is distinct from an empty collection. */
export function openWpsDocumentKeys(host: HostId, app: WpsObject = wpsApp()): Map<string, WpsObject> | null {
  return attempt(() => {
    const documents = app[DOCUMENT_COLLECTION[host]];
    const count = Number(documents.Count);
    const open = new Map<string, WpsObject>();
    for (let index = 1; index <= count; index++) {
      const document = documents.Item(index);
      const key = wpsDocumentKey(document);
      if (!key) return null;
      open.set(key, document);
    }
    return open;
  }, null);
}

/** A pane keeps the object it opened with, even when WPS's active tab changes. The object follows Save As. */
export function createWpsDocumentBinding() {
  let binding: { host: HostId; key: string; onRename?: (key: string) => void; document?: WpsObject } | undefined;
  return {
    bind(host: HostId, key: string, onRename?: (key: string) => void) {
      binding = { host, key, onRename };
      this.document(host);
    },
    document(host: HostId): WpsObject {
      if (binding?.host !== host) return activeWpsDocument(host);
      if (!binding.document) {
        const active = attempt(() => activeWpsDocument(host), null);
        binding.document = wpsDocumentKey(active) === binding.key ? active : openWpsDocumentKeys(host)?.get(binding.key);
      }
      const key = wpsDocumentKey(binding.document);
      if (key && key !== binding.key) {
        binding.key = key;
        binding.onRename?.(key);
      }
      return binding.document;
    },
    isActive(host: HostId): boolean {
      if (binding?.host !== host) return true;
      const key = wpsDocumentKey(this.document(host));
      return Boolean(key && key === wpsDocumentKey(attempt(() => activeWpsDocument(host), null)));
    },
  };
}

export const wpsPaneDocument = createWpsDocumentBinding();

export async function readWpsDocumentName(host: HostId): Promise<string | null> {
  return attempt(() => String(wpsPaneDocument.document(host)?.Name ?? "") || null, null);
}
