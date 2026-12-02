import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
// @ts-expect-error bin/ is plain JavaScript
import { WPS_TYPES, publishXmlPath, registerWps, unregisterWps, wpsInstalled } from "../bin/wps-addin.mjs";

let dir: string;
let env: Record<string, string>;
beforeEach(() => {
  dir = fs.mkdtempSync(path.join(os.tmpdir(), "wps-addin-"));
  env = { APPDATA: path.join(dir, "Roaming"), LOCALAPPDATA: path.join(dir, "Local") };
});
afterEach(() => fs.rmSync(dir, { recursive: true, force: true }));

const OTHER = '<jspluginonline name="someone-else" type="et" url="http://127.0.0.1:3889/" debug="" enable="enable_dev" install="null" />';
const read = () => fs.readFileSync(publishXmlPath(env), "utf8");

describe("registering the add-in in WPS", () => {
  it("lists one entry per WPS application the pane works in, pointing at the bridge", () => {
    const result = registerWps({ origin: "https://localhost:8765", env });
    expect(result.changed).toBe(true);
    for (const type of WPS_TYPES as string[]) expect(read()).toContain(`name="office-partner-${type}" type="${type}" url="https://localhost:8765/addin/wps/"`);
  });

  it("writes nothing the second time", () => {
    registerWps({ origin: "https://localhost:8765", env });
    const before = read();
    const mtime = fs.statSync(publishXmlPath(env)).mtimeMs;
    expect(registerWps({ origin: "https://localhost:8765", env }).changed).toBe(false);
    expect(read()).toBe(before);
    expect(fs.statSync(publishXmlPath(env)).mtimeMs).toBe(mtime);
  });

  it("follows the bridge to another port without duplicating entries", () => {
    registerWps({ origin: "https://localhost:8765", env });
    expect(registerWps({ origin: "https://localhost:8777", env }).changed).toBe(true);
    expect(read().match(/office-partner-/g)).toHaveLength((WPS_TYPES as string[]).length);
    expect(read()).not.toContain("8765");
  });

  it("keeps other add-ins and removes only its own", () => {
    fs.mkdirSync(path.dirname(publishXmlPath(env)), { recursive: true });
    fs.writeFileSync(publishXmlPath(env), `<?xml version="1.0" encoding="UTF-8"?>\n<jsplugins>\n  ${OTHER}\n</jsplugins>\n`);
    registerWps({ origin: "https://localhost:8765", env });
    expect(read()).toContain('name="someone-else"');
    expect(read()).toContain("office-partner-");
    expect(unregisterWps({ env }).changed).toBe(true);
    expect(read()).toContain('name="someone-else"');
    expect(read()).not.toContain("office-partner-");
    expect(unregisterWps({ env }).changed).toBe(false);
  });

  it("leaves a list it does not understand alone", () => {
    fs.mkdirSync(path.dirname(publishXmlPath(env)), { recursive: true });
    const odd = "<jsplugins><jsplugin name=\"x\">nested</jsplugin></jsplugins>";
    fs.writeFileSync(publishXmlPath(env), odd);
    expect(registerWps({ origin: "https://localhost:8765", env })).toMatchObject({ changed: false, skipped: "unrecognized" });
    expect(unregisterWps({ env })).toMatchObject({ changed: false, skipped: "unrecognized" });
    expect(read()).toBe(odd);
  });

  it("removes nothing when nothing was registered", () => {
    expect(unregisterWps({ env }).changed).toBe(false);
    expect(fs.existsSync(publishXmlPath(env))).toBe(false);
  });
});

describe("finding WPS", () => {
  it("is installed when its folder exists for the user", () => {
    expect(wpsInstalled(env)).toBe(false);
    fs.mkdirSync(path.join(env.LOCALAPPDATA!, "Kingsoft", "WPS Office"), { recursive: true });
    expect(wpsInstalled(env)).toBe(true);
  });
});
