#!/usr/bin/env node
import { spawn, spawnSync } from "node:child_process";
import { existsSync, mkdirSync, openSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import https from "node:https";
import os from "node:os";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import runtimeStore from "./runtime-store.cjs";
import { packageNameOf, stopBridgeForUpdate, stopPackageProcesses, updatePackage } from "./update.mjs";
import { setWindowsStartup } from "./windows-startup.mjs";
import { registerWps, unregisterWps, wpsInstalled } from "./wps-addin.mjs";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const dataDir = runtimeStore.home();
const cert = path.join(dataDir, "localhost.crt");
const key = path.join(dataDir, "localhost.key");
const pidFile = path.join(dataDir, "bridge.pid");
const configFile = path.join(dataDir, "config.json");
const manifest = path.join(root, "frontend", "manifest.xml");
const bridge = path.join(root, "dist", "bridge", "src", "index.js");
const windowsScript = path.join(root, "scripts", "package-windows.ps1");

function fail(message) { throw new Error(message); }
function requireWindows() {
  if (process.platform !== "win32") fail("This package currently supports Word, Excel and PowerPoint desktop on Windows. Run it from Windows PowerShell, not from WSL or another OS.");
}
function powershell(action, extra = []) {
  const result = spawnSync("powershell.exe", ["-NoProfile", "-ExecutionPolicy", "Bypass", "-File", windowsScript,
    "-Action", action, "-DataDir", dataDir, "-ManifestPath", manifest,
    "-NodePath", process.execPath, "-CliPath", fileURLToPath(import.meta.url), ...extra], { stdio: "inherit" });
  if (result.error) throw result.error;
  if (result.status !== 0) fail(`Windows setup failed (${action}, exit ${result.status ?? "unknown"}).`);
}
/**
 * Tell WPS Office where the add-in is, when WPS is installed (it uses the same bridge and certificate as Office). Idempotent and
 * quiet when there is nothing to do; WPS installed after the product is picked up at the next start. Never stops a start or setup.
 */
function ensureWpsAddin() {
  try {
    if (process.platform !== "win32" || !wpsInstalled()) return;
    const result = registerWps({ origin: `https://localhost:${Number(process.env.BRIDGE_PORT ?? 8765)}` });
    if (result.changed) console.log("Registered the add-in in WPS Office. Restart WPS, then open the Office Partner tab.");
    else if (result.skipped) console.warn(`WPS Office add-in list ${result.file} has entries this tool does not understand; Office Partner was not added to it.`);
  } catch (error) {
    console.warn(`Could not register the add-in in WPS Office: ${error instanceof Error ? error.message : String(error)}`);
  }
}
function livePid() {
  if (!existsSync(pidFile)) return null;
  const pid = Number(readFileSync(pidFile, "utf8"));
  if (!Number.isSafeInteger(pid) || pid <= 0) return null;
  try { process.kill(pid, 0); return pid; } catch { return null; }
}
/** The leftover-process-record helpers live beside the gateway CLI, which uses them too. */
const recordTools = () => import(pathToFileURL(path.join(root, "gateway", "bin", "process-record.mjs")).href);
/** Any release of this product, wherever it is installed: node running dist/bridge/src/index.js. */
const BRIDGE_PROCESS = /node(?:\.exe)?"?\s+"?[^"]*[\\/]dist[\\/]bridge[\\/]src[\\/]index\.js/i;
function bridgeEnv() {
  return { ...process.env, BRIDGE_CERT: cert, BRIDGE_KEY: key, BRIDGE_CONFIG: configFile,
    OFFICE_PARTNER_DATA_DIR: dataDir, OFFICE_PARTNER_BRIDGE_INSTANCE: cryptoInstance(),
    OFFICE_PARTNER_CONTROL_TOKEN: existsSync(path.join(dataDir, "control-token.txt")) ? readFileSync(path.join(dataDir, "control-token.txt"), "utf8").trim() : undefined,
    OFFICE_PARTNER_LOG_FILE: path.join(dataDir, "bridge-events.log"),
    BRIDGE_USAGE_FILE: process.env.BRIDGE_USAGE_FILE ?? path.join(dataDir, "usage.jsonl") };
}
function cryptoInstance() { return `${process.pid}-${Date.now()}-${Math.random().toString(36).slice(2)}`; }
/** True when the bridge answers and takes requests. One that answers but is in maintenance (stopping, or half closed by an interrupted stop) is not ready. */
async function health() {
  return new Promise((resolve) => {
    if (!existsSync(cert)) return resolve(false);
    const req = https.get("https://127.0.0.1:8765/health", { ca: readFileSync(cert), timeout: 1000 }, (res) => {
      let body = "";
      res.on("data", (chunk) => { if (body.length < 65536) body += chunk; });
      res.on("end", () => {
        let maintenance = false;
        try { maintenance = JSON.parse(body).maintenance === true; } catch { /* an older bridge answers without it */ }
        resolve(res.statusCode === 200 && !maintenance);
      });
      res.on("error", () => resolve(false));
    });
    req.on("error", () => resolve(false));
    req.on("timeout", () => { req.destroy(); resolve(false); });
  });
}
async function waitForHealth(ms) {
  for (let waited = 0; waited < ms; waited += 200) {
    if (await health()) return true;
    await new Promise((resolve) => setTimeout(resolve, 200));
  }
  return false;
}
/** Creates the localhost certificate, or renews it well before it expires (see certificate.mjs). True when it changed. */
async function ensureCertificate() {
  const { ensureCertificate: ensure } = await import("./certificate.mjs");
  const result = await ensure({ dir: dataDir, sharedDir: path.join(process.env.LOCALAPPDATA || os.homedir(), "Agent Gateway") });
  if (result.reused) console.log("Reusing the Agent Gateway certificate.");
  if (result.status === "renewed") console.log("Renewed the localhost certificate before it expires.");
  return result.status === "renewed";
}
async function start() {
  if (!existsSync(cert) || !existsSync(key)) fail("Run 'office-partner setup' first.");
  // Every start (also the one at sign-in) renews a certificate that expires soon; a running bridge still serves the old one.
  if (await ensureCertificate() && await health()) await stop();
  ensureWpsAddin();
  if (await health()) { console.log("Bridge is already running at https://localhost:8765"); return; }
  const recorded = livePid();
  if (recorded) {
    // A process number alone proves nothing: after a restart Windows gives the same number to another program.
    const { processOwner, decideRecorded } = await recordTools();
    const action = await decideRecorded(processOwner(recorded, line => BRIDGE_PROCESS.test(line)), { repair: true, waitHealthy: () => waitForHealth(30_000) }); // start always ends with a working bridge: our own stuck process is replaced
    if (action === "ready") { console.log("Bridge is already running at https://localhost:8765"); return; }
    if (action === "kill") {
      process.kill(recorded);
      for (let i = 0; i < 25 && livePid(); i++) await new Promise((resolve) => setTimeout(resolve, 200));
    }
    rmSync(pidFile, { force: true });
  }
  if (!existsSync(bridge)) fail("Package is missing its compiled bridge. Reinstall the package.");
  mkdirSync(dataDir, { recursive: true });
  const out = openSync(path.join(dataDir, "bridge.log"), "a");
  const err = openSync(path.join(dataDir, "bridge.err.log"), "a");
  const child = spawn(process.execPath, [bridge], { cwd: root, env: bridgeEnv(), detached: true, windowsHide: true,
    stdio: ["ignore", out, err] });
  child.unref();
  writeFileSync(pidFile, String(child.pid));
  // Right after an install Windows is still scanning thousands of new files, so a healthy start can take well over
  // the few seconds it takes later; stop waiting early only if the process has already died.
  for (let i = 0; i < 150; i++) {
    await new Promise((resolve) => setTimeout(resolve, 200));
    if (await health()) { console.log("Bridge ready at https://localhost:8765"); return; }
    if (!livePid()) break;
  }
  if (!livePid()) rmSync(pidFile, { force: true });
  fail(`Bridge did not start. See ${path.join(dataDir, "bridge.err.log")}`);
}
async function stop() {
  const pid = livePid();
    const { controlRequest } = await import("./manage.mjs");
    const status = await controlRequest(dataDir, "addin", "health");
    if (status.busy) fail("The assistant is still working. Stop the response before stopping the bridge.");
    if (status.error) fail(status.error);
    if (status.running) {
      const shutdown = await controlRequest(dataDir, "addin", "shutdown");
      if (shutdown.ok) {
        for (let i = 0; i < 100; i++) {
          if ((await controlRequest(dataDir, "addin", "health")).absent) { rmSync(pidFile, { force: true }); return; }
          await new Promise(resolve => setTimeout(resolve, 100));
        }
        fail("Bridge shutdown timed out. Use office-partner doctor before retrying.");
      }
      if (shutdown.error === "SERVICE_BUSY" || status.controlled) fail(`${shutdown.error ?? "SERVICE_CONTROL_UNAVAILABLE"}${shutdown.status ? ` (HTTP ${shutdown.status})` : ""}`);
      if (!pid) fail("Legacy bridge has no process record. Stop it from its original installation.");
    }
  if (pid) {
    // Legacy bridge: confirm this PID is Node executing this installation before terminating it.
    if (process.platform !== "win32") fail("Legacy bridge ownership could not be verified. Stop it from its original installation.");
    const escapedBridge = bridge.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const strict = new RegExp(escapedBridge + '(?=["\\s]|$)', "i");
    const owner = (await recordTools()).processOwner(pid, line => strict.test(line));
    if (owner === "unknown") fail("Could not verify the recorded bridge process.");
    // Nothing answers and the recorded number now belongs to another program: the record is left over from before a restart.
    if (owner === "other" && (await health()) === false) { rmSync(pidFile, { force: true }); return; }
    if (owner !== "ours") fail("Bridge PID belongs to another process; no process was stopped.");
    process.kill(pid);
    for (let i = 0; i < 25; i++) {
      try { process.kill(pid, 0); } catch { break; }
      await new Promise((resolve) => setTimeout(resolve, 200));
    }
    try { process.kill(pid, 0); fail("Bridge did not stop; its process record was retained."); }
    catch (error) { if (error.code !== "ESRCH") throw error; }
    console.log(`Stopped bridge process ${pid}`);
  }
  rmSync(pidFile, { force: true });
}

const gatewayBin = path.join(root, "gateway", "bin", "agent-gateway.mjs");
const gatewayDir = process.env.AGENT_GATEWAY_HOME ?? path.join(process.env.LOCALAPPDATA || path.join(os.homedir(), ".config"), "Agent Gateway");

/** Runs one Agent Gateway CLI command; its own output and exit code are passed through. */
function gateway(args) {
  if (!existsSync(gatewayBin)) fail("This installation is missing the gateway. Reinstall office-partner.");
  const result = spawnSync(process.execPath, [gatewayBin, ...args], { stdio: "inherit", env: { ...process.env, OFFICE_PARTNER_GATEWAY_MANAGED: "1" } });
  if (result.error) throw result.error;
  if (result.status !== 0) { process.exitCode = result.status ?? 1; return false; }
  return true;
}
function tail(file, lines = 40) {
  if (!existsSync(file)) return [];
  return readFileSync(file, "utf8").split(/\r?\n/).filter(Boolean).slice(-lines);
}
function logsAddin() {
  for (const name of ["bridge.err.log", "bridge.log", "bridge-events.log"]) {
    console.log(`--- ${path.join(dataDir, name)}`);
    console.log(tail(path.join(dataDir, name)).join("\n") || "(empty)");
  }
}
function readConfig() {
  try { return JSON.parse(readFileSync(configFile, "utf8")); } catch { return {}; }
}
/** Hostnames the bridge answers to besides localhost/127.0.0.1/::1; stored in config.json (env vars do not reach the sign-in startup entry). */
function allowHost(names, remove) {
  const config = readConfig();
  const current = Array.isArray(config.allowedHosts) ? config.allowedHosts.filter(name => typeof name === "string") : [];
  if (!names.length) {
    console.log(current.length ? `Extra allowed hostnames: ${current.join(", ")}` : "No extra hostnames allowed. The bridge answers to localhost, 127.0.0.1 and ::1.");
    return;
  }
  const clean = names.map(name => name.trim().toLowerCase().replace(/^\[(.*)\]$/, "$1"));
  for (const name of clean) if (!/^[a-z0-9.:_-]+$/.test(name) || name.length > 253) fail(`'${name}' is not a hostname or IP address (leave out http:// and the port).`);
  const next = remove ? current.filter(name => !clean.includes(name)) : [...new Set([...current, ...clean])];
  mkdirSync(dataDir, { recursive: true });
  writeFileSync(configFile, JSON.stringify({ ...config, allowedHosts: next }, null, 2) + "\n", { mode: 0o600 });
  console.log(`${remove ? "Removed" : "Allowed"}: ${clean.join(", ")}. Restart the bridge to apply: office-partner restart`);
}
async function testSessions(command, rest) {
  const { TestSessions } = await import(pathToFileURL(path.join(root, "dist", "bridge", "src", "test-sessions.js")).href);
  const store = new TestSessions(path.join(dataDir, "sessions"));
  if (command === "sessions") {
    const list = store.list();
    if (!list.length) { console.log("No saved sign-ins. Create one: office-partner login <name> <url>"); return; }
    for (const item of list) console.log(`${item.name.padEnd(16)} saved ${item.savedAt.slice(0, 16).replace("T", " ")}  sites: ${item.origins.join(", ")}`);
    return;
  }
  const name = rest.find(arg => !arg.startsWith("--"));
  if (!name || !/^[a-z0-9][a-z0-9_-]{0,31}$/.test(name)) fail(`Usage: office-partner ${command} <name>${command === "login" ? " <url>" : ""}  (name: lowercase letters, digits, - and _)`);
  if (command === "logout") { console.log(store.remove(name) ? `Removed the saved sign-in '${name}'.` : `No saved sign-in named '${name}'.`); return; }
  const positional = rest.filter(arg => !arg.startsWith("--"));
  const url = positional[1];
  if (!url) fail("Usage: office-partner login <name> <url> [--origin <url>]...   e.g. office-partner login admin https://staging.example.com");
  const extra = rest.flatMap((arg, index) => arg === "--origin" && rest[index + 1] ? [rest[index + 1]] : []);
  const { loginSession } = await import(pathToFileURL(path.join(root, "dist", "bridge", "src", "test-login.js")).href);
  const { createInterface } = await import("node:readline");
  const waitForPerson = () => new Promise(resolve => {
    const rl = createInterface({ input: process.stdin, output: process.stdout });
    rl.question("When you are signed in and can see the home page, press Enter here to save the session... ", () => { rl.close(); resolve(); });
  });
  try {
    const { origins } = await loginSession({ name, url, extraOrigins: extra, store, toolsDir: path.join(dataDir, "tools"), waitForPerson, out: line => console.log(line) });
    console.log(`Saved sign-in '${name}'. The assistant can use it on: ${origins.join(", ")}`);
    console.log("Next: in Excel, open the chat and type /qa. A saved sign-in expires like any login; if the assistant lands on a sign-in page, run this command again.");
  } catch (error) { fail(error instanceof Error ? error.message : String(error)); }
}
async function siteKnowledge(rest) {
  const { SiteKnowledge, siteKey } = await import(pathToFileURL(path.join(root, "dist", "bridge", "src", "site-knowledge.js")).href);
  const store = new SiteKnowledge(path.join(dataDir, "knowledge"));
  const [first, second, third] = rest;
  if (first === "path") { console.log(store.dir); return; }
  const check = url => { if (!siteKey(url)) fail(`'${url}' is not a web address (use https://host, with the port if any).`); return url; };
  if (first === "show" || first === "delete") {
    if (!second || !third) fail(`Usage: office-partner knowledge ${first} <url> <note>`);
    try {
      if (first === "delete") { console.log(store.delete(check(second), third) ? `Deleted '${third}'.` : `No note '${third}'.`); return; }
      const { entry, content } = store.read(check(second), third);
      console.log(`${entry.name} [${entry.kind}] verified ${entry.updated}\n${entry.summary}\n\n${content}`);
    } catch (error) { fail(error instanceof Error ? error.message : String(error)); }
    return;
  }
  if (first) {
    const list = store.list(check(first));
    if (!list.length) { console.log(`No notes yet for ${first}.`); return; }
    for (const item of list) console.log(`${item.name.padEnd(24)} ${item.kind.padEnd(11)} ${item.updated}  ${item.summary}`);
    return;
  }
  console.log(`Notes folder: ${store.dir}`);
  const sites = store.sites();
  if (!sites.length) console.log("No notes yet. The assistant saves them after it has learned something about a system.");
  for (const site of sites) console.log(`  ${site}`);
}
async function testScripts(rest) {
  const { TestScripts } = await import(pathToFileURL(path.join(root, "dist", "bridge", "src", "test-scripts.js")).href);
  const { siteKey } = await import(pathToFileURL(path.join(root, "dist", "bridge", "src", "site-knowledge.js")).href);
  const store = new TestScripts(path.join(dataDir, "scripts"));
  const [first, second, third] = rest;
  if (first === "path") { console.log(store.dir); return; }
  const check = url => { if (!siteKey(url)) fail(`'${url}' is not a web address (use https://host, with the port if any).`); return url; };
  if (first === "show" || first === "delete") {
    if (!second || !third) fail(`Usage: office-partner scripts ${first} <url> <case id>`);
    try {
      if (first === "delete") { console.log(store.delete(check(second), third) ? `Deleted '${third}'.` : `No script for '${third}'.`); return; }
      console.log(store.read(check(second), third));
    } catch (error) { fail(error instanceof Error ? error.message : String(error)); }
    return;
  }
  if (first) {
    const list = store.list(check(first));
    if (!list.length) { console.log(`No scripts yet for ${first}.`); return; }
    for (const item of list) console.log(`${item.caseId.padEnd(20)} ${item.outcome.padEnd(16)} ${item.tested}  ${item.title}`);
    console.log(`\nFiles: ${path.join(store.dir, siteKey(first))}`);
    return;
  }
  console.log(`Scripts folder: ${store.dir}`);
  const sites = store.sites();
  if (!sites.length) console.log("No scripts yet. The assistant saves one for each test case that passes or fails because of the application.");
  for (const site of sites) console.log(`  ${site}`);
}
const TARGETS = { addin: "addin", app: "addin", gateway: "gateway", all: "all" };
const HELP = `Usage: office-partner <command> [addin|gateway|all]

  setup      Register and start. No target = the Office add-in (Word, Excel, PowerPoint). 'all' sets up both.
  start      Start the bridge (add-in) or the gateway.
  stop       Stop it.
  restart    Stop, then start.
  status     Show what is running (default: both).
  info       Show the gateway URL and token (add --copy to copy the token).
  logs       Show recent log lines.
  doctor     Check installation/services (default: both). --provider <id> --probe checks a CLI; --mcp checks local tool schemas.
             --json prints a report; --output <new-file.json> saves it.
             --host excel|word|powerpoint selects MCP host.
  providers  list | install <provider> | remove <provider> | login <provider>. CLI versions are pinned by this release.
  rollback   rollback <version> installs that version of the whole package from npm.
  fix        Start the bridge and gateway again if the pane does not open (Start Menu: Office Partner - Fix connection).
  diagnostics export <new-file.json> saves diagnostic metadata for support.
  debug      on | off (on expires after 15 minutes).
  login      Sign in once for the QA assistant: login <name> <url> [--origin <url>]. Also: sessions, logout <name>.
  knowledge  What the assistant has learned about each system: knowledge [<url>] | show <url> <note> | delete <url> <note> | path.
  scripts    Playwright regression scripts saved per test case: scripts [<url>] | show <url> <case id> | delete <url> <case id> | path.
  mcp-peer   MCP server for a terminal agent to ask the assistant of an open Office file. Register once: claude mcp add office-partner -- office-partner mcp-peer
  allow-host Let the bridge answer to another hostname/IP (e.g. a WSL IP): allow-host <name> [--remove]; no name lists them.
  update     Install the latest release and the CLI versions that go with it (always the whole package). --from <spec|.tgz> installs that instead.
  uninstall  Stop and remove registration and startup entries.

Gateway settings use: office-partner gateway <config|alias|model-name|provider|models|warmup|autostart> ...
Examples: office-partner setup            office-partner setup gateway
          office-partner start all        office-partner info --copy`;

async function main() {
  let args = process.argv.slice(2).filter(arg => arg !== "--help");
  const providersAt = args.indexOf("--providers");
  const providersSpec = providersAt >= 0 ? args[providersAt + 1] : undefined;
  if (providersAt >= 0 && (!providersSpec || providersSpec.startsWith("--"))) fail("Use setup --providers copilot,codex (or none).");
  const skipProviders = args.includes("--skip-providers");
  args = args.filter((arg, index) => arg !== "--skip-providers" && (providersAt < 0 || index !== providersAt && index !== providersAt + 1));
  if (providersSpec && providersSpec !== "none" && !providersSpec.split(",").every(id => runtimeStore.ids.includes(id))) fail("Unknown provider in --providers.");
  // `update --from <npm spec or .tgz>` installs that instead of the latest release (mirrors, offline, testing).
  const fromAt = args.indexOf("--from");
  const updateSpec = fromAt >= 0 ? args[fromAt + 1] : undefined;
  if (fromAt >= 0) {
    if (!updateSpec || updateSpec.startsWith("--")) fail("Usage: office-partner update --from <npm spec or path to a .tgz>");
    args = args.filter((_, index) => index !== fromAt && index !== fromAt + 1);
  }
  const command = args[0] || "help";
  if (command === "help" || process.argv.includes("--help")) { console.log(HELP); return; }
  if (command === "doctor" || command === "gateway" && args[1] === "doctor") {
    const { doctorMain } = await import("./doctor.mjs");
    process.exitCode = await doctorMain(command === "doctor" ? args.slice(1) : ["gateway", ...args.slice(2)], { root }).catch(() => {
      console.error("Doctor could not run. Check doctor arguments, the report output destination and the bin/doctor files.");
      return 2;
    });
    return;
  }
  // Provider CLIs, diagnostics and the sign-in start (with its retries) live in manage.mjs; they run from this package.
  if (["providers", "diagnostics", "debug", "fix"].includes(command) || command === "start" && args.includes("--at-logon")) {
    const { managementMain } = await import("./manage.mjs");
    await managementMain(args, { root, dataDir }); return;
  }
  if (command === "gateway") { gateway(args.slice(1)); return; }
  if (command === "login" || command === "sessions" || command === "logout") { await testSessions(command, args.slice(1)); return; }
  if (command === "knowledge") { await siteKnowledge(args.slice(1)); return; }
  if (command === "scripts") { await testScripts(args.slice(1)); return; }
  // stdout belongs to the MCP protocol: nothing else may print here.
  if (command === "mcp-peer") { await import(pathToFileURL(path.join(root, "dist", "excel_mcp", "src", "peer-cli.js")).href); return; }
  if (command === "allow-host") { allowHost(args.slice(1).filter(arg => !arg.startsWith("--")), args.includes("--remove")); return; }
  const flags = args.filter(arg => arg.startsWith("--"));
  const positional = args.filter(arg => !arg.startsWith("--"));
  const given = command === "rollback" ? undefined : TARGETS[positional[1]];
  if (positional[1] && !given && command !== "rollback") fail(`Unknown target: ${positional[1]}. Use addin, gateway or all.`);
  const everything = ["status", "doctor", "update", "rollback", "info", "token"].includes(command);
  const target = given ?? (everything ? "all" : "addin");
  const wantAddin = target !== "gateway", wantGateway = target !== "addin";
  if (command === "setup") {
    const { installRuntime } = await import("./runtime-manager.mjs");
    let selected = providersSpec;
    // A CLI the product installed before is brought to the version of this release (an update runs setup); on a fresh machine the person chooses.
    if (selected === undefined) selected = runtimeStore.readState(dataDir).selected.join(",") || undefined;
    if (!skipProviders && selected === undefined && process.stdin.isTTY) {
      const { createInterface } = await import("node:readline/promises");
      const input = createInterface({ input: process.stdin, output: process.stdout });
      try { selected = (await input.question("Providers to install (copilot, claude, codex, opencode, antigravity; comma separated; Enter keeps existing CLIs): ")).trim() || "none"; }
      finally { input.close(); }
      if (selected !== "none" && !selected.split(",").every(id => runtimeStore.ids.includes(id))) fail("Unknown provider selection.");
    }
    if (!skipProviders && selected && selected !== "none") {
      for (const provider of selected.split(",")) {
        console.log(`Installing the private ${provider} CLI version for this release. Your system CLI is kept.`);
        try { await installRuntime(root, provider, { dataDir }); }
        catch (error) {
          console.error(`${provider}: ${String(error).includes("NATIVE_PREFLIGHT_AUTH_REQUIRED") ? "private CLI installed; sign in from the Office Partner pane (Settings, Sign in)" : "managed installation was not activated"}. The previous CLI configuration is retained. Retry with office-partner providers install ${provider}.`);
        }
      }
    }
  }
  // The add-in needs Word, Excel or PowerPoint desktop on Windows; the gateway does not. Each part
  // runs on its own, so a failure in one never prevents the other from running.
  const addin = fn => async () => { requireWindows(); await fn(); };
  const steps = [];
  const add = (name, fn) => steps.push([name, fn]);
  const gatewayStep = args => () => { if (!gateway(args)) throw new Error("see the output above"); };

  switch (command) {
    case "setup":
      if (wantAddin) add("Add-in", addin(async () => {
        await ensureCertificate();
        // --no-sideload: the manifest comes from Microsoft 365 centralized deployment, so no per-user developer registration.
        powershell("register", flags.includes("--no-sideload") ? ["-NoSideload"] : []);
        ensureWpsAddin();
        setWindowsStartup("addin", { dataDir, cliPath: fileURLToPath(import.meta.url) });
        await stop();
        await start();
        console.log("Restart Word, Excel and PowerPoint, then open Home > Office Partner. Use Settings > Sign in to GitHub Copilot for device-code sign-in; other providers use their own CLI login.");
      }));
      if (wantGateway) add("Gateway", gatewayStep(["setup"]));
      break;
    case "update":
    case "rollback":
      add("Update", addin(async () => {
        const { updateTarget } = await import("./manage.mjs");
        const rollback = command === "rollback";
        if (rollback && !/^\d+\.\d+\.\d+(?:-[\w.-]+)?$/.test(positional[1] ?? "")) fail("Usage: office-partner rollback <version> (installs that version from npm)");
        const spec = await updateTarget(root, rollback ? `${packageNameOf(root)}@${positional[1]}` : updateSpec, { allowDowngrade: rollback || args.includes("--allow-downgrade") });
        // The gateway ships in the same package: stop it while files are replaced, then start the new one.
        const gatewaySetUp = existsSync(path.join(gatewayDir, "token.txt"));
        if (gatewaySetUp) gateway(["stop"]);
        try {
          await updatePackage({
            root, dataDir, nodePath: process.execPath, wasRunning: Boolean(livePid()), spec: /\.tgz$/i.test(spec) ? path.resolve(spec) : spec,
            // Also stop what the bridge started (relay, helper scripts): any of them can keep npm from replacing the folder.
            stop: () => stopBridgeForUpdate({ gentle: stop, sweep: () => stopPackageProcesses({ root }) }),
          });
        }
        finally {
          if (gatewaySetUp) spawnSync(process.execPath, [fileURLToPath(import.meta.url), "gateway", "start"], { stdio: "inherit" });
        }
      }));
      break;
    case "start":
      if (wantAddin) add("Add-in", addin(() => start()));
      if (wantGateway) add("Gateway", gatewayStep(["start", ...flags.filter(flag => flag === "--repair")]));
      break;
    case "stop":
      if (wantGateway) add("Gateway", gatewayStep(["stop"]));
      if (wantAddin) add("Add-in", addin(stop));
      break;
    case "restart":
      if (wantGateway) add("Gateway", gatewayStep(["restart"]));
      if (wantAddin) add("Add-in", addin(async () => { await stop(); await start(); }));
      break;
    case "status":
      if (wantAddin) add("Add-in", async () => console.log((await health()) ? "Add-in bridge: running at https://localhost:8765" : "Add-in bridge: stopped or unhealthy"));
      if (wantGateway) add("Gateway", gatewayStep(["status"]));
      break;
    case "info":
    case "token":
      if (wantAddin && target === "all") add("Add-in", async () => console.log("Add-in bridge: https://localhost:8765 (the add-in connects automatically; no token needed)"));
      if (wantGateway) add("Gateway", () => {
        if (!existsSync(path.join(gatewayDir, "token.txt"))) console.log("Gateway: not set up. Run: office-partner setup gateway");
        else gatewayStep([command, ...flags])();
      });
      break;
    case "logs":
      if (wantAddin) add("Add-in", logsAddin);
      if (wantGateway) add("Gateway", gatewayStep(["logs"]));
      break;
    case "uninstall":
      if (wantGateway) add("Gateway", gatewayStep(["uninstall"]));
      if (wantAddin) add("Add-in", addin(async () => {
        await stop();
        setWindowsStartup("addin", { dataDir, enabled: false });
        powershell("unregister");
        try { unregisterWps(); } catch { /* WPS was never set up for this user */ }
        rmSync(cert, { force: true });
        rmSync(key, { force: true });
        console.log(`Registration removed. User data remains at ${dataDir}`);
      }));
      break;
    default:
      fail(`Unknown command: ${command}. Run office-partner help.`);
  }
  for (const [name, step] of steps) {
    try { await step(); }
    catch (error) { console.error(`${name}: ${error.message || error}`); process.exitCode = 1; }
  }
}
main().catch((error) => { console.error(error.message || error); process.exitCode = 1; });
