import { EventEmitter } from "node:events";
import { beforeEach, describe, expect, it, vi } from "vitest";
import { ClaudeAdapter } from "../providers/src/claude/adapter.js";
import { CodexAdapter } from "../providers/src/codex/adapter.js";
import { CopilotAdapter } from "../providers/src/copilot/adapter.js";
import { OpencodeAdapter } from "../providers/src/opencode/adapter.js";
import { ProviderLoginError } from "../providers/src/login.js";
import type { ProviderAdapter, ProviderRuntime } from "../providers/src/types.js";

const { spawnMock, authStatus, currentAuth, logoutAccount } = vi.hoisted(() => ({
  spawnMock: vi.fn(), authStatus: vi.fn(), currentAuth: vi.fn(), logoutAccount: vi.fn(),
}));
vi.mock("cross-spawn", () => ({ default: spawnMock }));
vi.mock("@github/copilot-sdk", () => ({
  RuntimeConnection: { forStdio: vi.fn() },
  CopilotClient: class {
    async start() {}
    getAuthStatus = authStatus;
    rpc = { account: { getCurrentAuth: currentAuth, logout: logoutAccount } };
    async stop() {}
  },
}));

/** A CLI that finishes at once with the given exit code. */
function finishing(code: number, stdout = "") {
  const child = Object.assign(new EventEmitter(), { stdout: new EventEmitter(), stderr: new EventEmitter(), stdin: null, exitCode: null, signalCode: null, kill: vi.fn(), unref: vi.fn() });
  queueMicrotask(() => { child.stdout.emit("data", Buffer.from(stdout)); child.emit("close", code); });
  return child;
}
const adapter = (kind: new (runtime: ProviderRuntime) => ProviderAdapter, binVar: string, env: NodeJS.ProcessEnv = {}) =>
  new kind({ env: { [binVar]: "logout-test", ...env }, bridgeUrl: "", mcp: { command: "", args: [] }, logger: { debug() {}, warn() {} } });

describe("signing a provider out", () => {
  beforeEach(() => spawnMock.mockReset().mockImplementation(() => finishing(0)));

  it.each([
    ["Claude", ClaudeAdapter, "CLAUDE_BIN", ["auth", "logout"]],
    ["Codex", CodexAdapter, "CODEX_BIN", ["logout"]],
  ] as const)("%s runs its own sign-out command", async (_name, kind, binVar, args) => {
    await adapter(kind, binVar).logout();
    expect(spawnMock).toHaveBeenCalledWith("logout-test", [...args], expect.anything());
  });

  it("reports a sign-out that did not work, without the CLI's own output", async () => {
    spawnMock.mockImplementation(() => finishing(1));
    await expect(adapter(CodexAdapter, "CODEX_BIN").logout()).rejects.toBeInstanceOf(ProviderLoginError);
  });

  it("OpenCode signs out the account it is told, and only a plain account id", async () => {
    const opencode = adapter(OpencodeAdapter, "OPENCODE_BIN");
    await expect(opencode.logout()).rejects.toThrow("Choose the account");
    await expect(opencode.logout("../x")).rejects.toThrow("Choose the account");
    await opencode.logout("openai");
    expect(spawnMock).toHaveBeenCalledWith("logout-test", ["providers", "logout", "openai"], expect.anything());
  });

  it("OpenCode stops its sign-in service around a sign-out, so the next account list is read fresh", async () => {
    const opencode = adapter(OpencodeAdapter, "OPENCODE_BIN");
    const service = { closed: false, close: vi.fn(() => { service.closed = true; }) };
    (opencode as unknown as { auth: typeof service }).auth = service;
    await opencode.logout("openai");
    expect(service.close).toHaveBeenCalled();
    expect(service.closed).toBe(true);
  });

  it.each([true, false])("Copilot signs out the active account over RPC and checks the result (signed out: %s)", async removed => {
    expect(CopilotAdapter.capabilities.logout).toBe(true);
    const signedIn = { isAuthenticated: true, authType: "user", login: "fixture", host: "github.com" };
    authStatus.mockReset().mockResolvedValueOnce(signedIn).mockResolvedValueOnce(removed ? { isAuthenticated: false } : signedIn);
    const authInfo = { type: "user", login: "fixture", host: "https://github.com" };
    currentAuth.mockReset().mockResolvedValue({ authInfo: { ...authInfo, copilotUser: {} } });
    logoutAccount.mockReset().mockResolvedValue({ hasMoreUsers: false });
    const operation = adapter(CopilotAdapter, "COPILOT_BIN", { COPILOT_BIN: process.execPath }).logout();
    if (removed) await operation;
    else await expect(operation).rejects.toThrow("Copilot is still signed in");
    expect(logoutAccount).toHaveBeenCalledOnce();
    expect(logoutAccount).toHaveBeenCalledWith({ authInfo });
    expect(authStatus).toHaveBeenCalledTimes(2);
  });

  it("does not try to remove external Copilot credentials", async () => {
    authStatus.mockReset().mockResolvedValue({ isAuthenticated: true, authType: "env" });
    logoutAccount.mockClear();
    await expect(adapter(CopilotAdapter, "COPILOT_BIN", { COPILOT_BIN: process.execPath }).logout()).rejects.toThrow("credentials supplied outside its CLI account");
    expect(logoutAccount).not.toHaveBeenCalled();
  });

  it("OpenCode only offers logout for stored credentials", async () => {
    const opencode = adapter(OpencodeAdapter, "OPENCODE_BIN");
    const catalog = vi.fn(async () => [
      { id: "github-copilot", name: "GitHub Copilot", connected: true, methods: [] },
      { id: "anthropic", name: "Anthropic", connected: true, methods: [] },
      { id: "opencode", name: "OpenCode Zen", connected: true, methods: [] },
    ]);
    Object.assign(opencode, { auth: { closed: false, catalog } });
    spawnMock.mockImplementation(() => finishing(0, "T  Credentials\n•  GitHub Copilot oauth\n—  1 credential\n\nT  Environment\n•  Anthropic ANTHROPIC_API_KEY\n—  1 environment variable\n"));
    expect(await opencode.accountInfo?.()).toMatchObject({ state: "signed_in", accounts: [
      { name: "GitHub Copilot", detail: "OAuth", logoutId: "github-copilot" },
      { name: "Anthropic", detail: "Environment credentials" },
    ] });
    expect((await opencode.loginAccounts?.())?.map(item => item.canLogout)).toEqual([true, false, false]);
    spawnMock.mockImplementation(() => finishing(0, "┌  Credentials\n└  0 credentials\n"));
    expect(await opencode.accountInfo?.()).toMatchObject({ state: "ready", accounts: [] });
  });
});
