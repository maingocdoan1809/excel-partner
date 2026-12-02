import type { HostId } from "../../../protocol/src/index.js";

/**
 * WPS Office exposes `window.Application`, a VBA-like object model with no type definitions. This file is the one place that
 * names that global; the rest of the WPS code goes through these helpers and the typed wrappers built on them.
 */
// eslint-disable-next-line @typescript-eslint/no-explicit-any
export type WpsObject = any;

export function wpsApp(): WpsObject {
  return (globalThis as { Application?: WpsObject }).Application;
}

/** The application WPS is running as: it reports itself under Microsoft's product names ("Microsoft Excel", ...). */
export function wpsHost(app: WpsObject = wpsApp()): HostId {
  const known = hostOf.get(app);
  if (known) return known;
  const name = String(app?.Name ?? "");
  const host: HostId = /word|writer/i.test(name) ? "word" : /power\s*point|presentation/i.test(name) ? "powerpoint" : "excel";
  if (app && typeof app === "object") hostOf.set(app, host); // the application's name never changes, and each read crosses into WPS
  return host;
}

const hostOf = new WeakMap<object, HostId>();

/** WPS names the open file in a different object per application. */
export function wpsDocument(host: HostId, app: WpsObject = wpsApp()): WpsObject {
  return host === "word" ? app.ActiveDocument : host === "powerpoint" ? app.ActivePresentation : app.ActiveWorkbook;
}
