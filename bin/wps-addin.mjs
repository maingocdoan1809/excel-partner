/**
 * Registers the Office Partner add-in in WPS Office. The add-in is the same web pane as in Microsoft Office, served by the same bridge
 * (`/addin/wps/`) over the same certificate; WPS only has to be told where it is. It reads
 * `%APPDATA%\kingsoft\wps\jsaddons\publish.xml` when it starts and loads each listed add-in from its address.
 *
 * Self-contained like the rest of bin/: no imports from outside bin/.
 */
import fs from "node:fs";
import os from "node:os";
import path from "node:path";

/** Prefix of the entries this product owns in publish.xml; other add-ins' entries are never touched. */
const WPS_ADDIN_NAME = "office-partner";

/** The WPS applications the pane can act in (`et` spreadsheets, `wps` writer, `wpp` presentation): spreadsheets so far. */
export const WPS_TYPES = ["et"];

const ENTRY = /<jsplugin(?:online)?\b[^>]*\/>/g;
const OWN_ENTRY = new RegExp(`\\bname="${WPS_ADDIN_NAME}-`);

export function publishXmlPath(env = process.env) {
  return path.join(env.APPDATA || path.join(os.homedir(), "AppData", "Roaming"), "kingsoft", "wps", "jsaddons", "publish.xml");
}

/** Whether WPS Office is on this machine (per user, or for all users). */
export function wpsInstalled(env = process.env) {
  const places = [
    env.LOCALAPPDATA && path.join(env.LOCALAPPDATA, "Kingsoft", "WPS Office"),
    env["ProgramFiles(x86)"] && path.join(env["ProgramFiles(x86)"], "Kingsoft", "WPS Office"),
    env.ProgramFiles && path.join(env.ProgramFiles, "Kingsoft", "WPS Office"),
    env.APPDATA && path.join(env.APPDATA, "kingsoft", "wps"),
  ];
  return places.some((place) => place && fs.existsSync(place));
}

/** The publish.xml entries of this product for a bridge at `origin` (for example https://localhost:8765). */
function ownEntries(origin) {
  return WPS_TYPES.map((type) => `<jspluginonline name="${WPS_ADDIN_NAME}-${type}" type="${type}" url="${origin}/addin/wps/" debug="" enable="enable_dev" install="null" customDomain="${origin}" />`);
}

function readEntries(file) {
  if (!fs.existsSync(file)) return { entries: [] };
  const text = fs.readFileSync(file, "utf8");
  const entries = text.match(ENTRY) ?? [];
  // Anything besides the root element and these entries is something this code does not understand: leave the file alone.
  const rest = text.replace(ENTRY, "").replace(/<\?xml[^>]*\?>/g, "").replace(/<!--[\s\S]*?-->/g, "").replace(/<\/?jsplugins\s*\/?>/g, "").trim();
  return rest ? { entries, unrecognized: true } : { entries };
}

function writeEntries(file, entries) {
  fs.mkdirSync(path.dirname(file), { recursive: true });
  fs.writeFileSync(file, `<?xml version="1.0" encoding="UTF-8"?>\n<jsplugins>\n${entries.map((entry) => `  ${entry}`).join("\n")}\n</jsplugins>\n`);
}

/**
 * Make WPS load the add-in from `origin`. Idempotent: the file is written only when it would change. Returns
 * `{ changed, file }`, or `{ changed: false, skipped: "unrecognized" }` for a publish.xml this code cannot merge into.
 */
export function registerWps({ origin, env = process.env }) {
  const file = publishXmlPath(env);
  const { entries, unrecognized } = readEntries(file);
  if (unrecognized) return { changed: false, file, skipped: "unrecognized" };
  const wanted = [...entries.filter((entry) => !OWN_ENTRY.test(entry)), ...ownEntries(origin)];
  const same = wanted.length === entries.length && wanted.every((entry, index) => entry === entries[index]);
  if (same) return { changed: false, file };
  writeEntries(file, wanted);
  return { changed: true, file };
}

/** Remove this product's entries, keeping everyone else's. */
export function unregisterWps({ env = process.env } = {}) {
  const file = publishXmlPath(env);
  const { entries, unrecognized } = readEntries(file);
  if (unrecognized) return { changed: false, file, skipped: "unrecognized" };
  const kept = entries.filter((entry) => !OWN_ENTRY.test(entry));
  if (kept.length === entries.length) return { changed: false, file };
  writeEntries(file, kept);
  return { changed: true, file };
}
