import type { HistoryAck, HistoryPage, HistorySave, HistoryStats, HistoryTranscript, StoredSession } from "../../protocol/src/history.js";
import {
  PROTOCOL_VERSION,
  MAX_SKILL_UPLOAD_BYTES,
  MAX_DELEGATED_TEXT,
  WORKBOOK_NAME_REQUEST,
  GO_TO_REQUEST,
  decodeServerMessage,
  encodeMessage,
  type ProviderEvent,
  type PlanUsage,
  type ProviderId,
  type ToolCapabilities,
  type BrowserFrameMessage,
  type ConnectedFile,
  type DelegatedPromptMessage,
  type ProviderStatusMessage,
  type PromptSelectionSnapshot,
  type ServerMessage,
  type ToolRequestMessage,
  type ToolResult,
  type RunSkillScriptInput,
  UserInputRequestSchema,
  CANCELLED_USER_INPUT,
  type UserInputRequest,
  type UserInputResponse,
} from "../../protocol/src/index.js";
import { activeHost, detectHost } from "./host/index.js";
import { approvalDetail, authorizeSkillScript, describeSiteKnowledgeApproval, describeTestBrowserApproval, executeWithPermission, type PermissionMode, type SiteKnowledgeApproval, type TestBrowserApproval } from "./permissions.js";
import { DEFAULT_PROVIDER } from "../../protocol/src/providers.js";
import type { LoginAccount, LoginChoice, ProviderAccountInfo, ProviderLoginStatus } from "../../protocol/src/provider-login.js";

export type BridgeState = "idle" | "connecting" | "open" | "closed";
export interface WorkspaceRoot { path: string; name: string; isDefault: boolean; removable: boolean }
export interface WorkspaceEntry { path: string; name: string; type: "folder" | "file"; size: number | null; supported: boolean }
export interface WorkspaceListing { path: string; entries: WorkspaceEntry[]; truncated: boolean }
export interface UploadedAttachment { id?: string; name: string; kind: "workbook" | "image" | "file" | "folder"; path: string }
export interface SkillTemplate { name: string; kind: "workbook" | "image" | "text"; size: number; path: string }
export interface AvailableSkill { name: string; description: string }
export interface InstalledSkill extends AvailableSkill { removable: boolean; enabled: boolean }
export interface SkillTextFile { file: string; content: string; revision: string }
export interface SavedReference { id: string; name: string; path: string; description: string; kind: "file" | "folder"; available: boolean }
export interface TestingSignIn { name: string; origins: string[]; savedAt: string; url: string }
export interface TestingNote { name: string; kind: string; summary: string; updated: string }
export interface TestingScript { caseId: string; title: string; outcome: "pass" | "fail_app_defect"; tested: string }
export interface TestingOverview {
  signIns: TestingSignIn[];
  notes: Array<{ site: string; notes: TestingNote[] }>;
  scripts: Array<{ site: string; scripts: TestingScript[] }>;
  pendingSignIn: { name: string; url: string } | null;
  folders: { sessions: string; knowledge: string; scripts: string };
}
export interface AutotestOverview {
  home: string;
  settings: import("../../protocol/src/autotest.js").AutotestSettings | null;
  kitInstalled: boolean; kitVersion: string; activeWorkbook: string | null; knowledge: number; dashboardPath: string;
  signIns: Array<{ name: string; url: string; savedAt: string }>;
  kitSync: { updated: string[]; backup: string | null; skipped: string };
  resultValues: Record<string, string>;
  runs: Array<{ id: string; phase: string; started: string; updated: string; counts: Record<string, number>; total: number; stopReason: string }>;
  runtime: { python: string | null; pythonOk: boolean; missing: string[]; ready: boolean; install: { state: "idle" | "running" | "done" | "failed"; log: string } };
}
export interface ModelCatalog { models: Array<{ id: string; name: string }>; defaultModelId: string | null }

interface ConnectedFileApproval { fileId?: string; name?: string; host?: string; action?: "message"; text?: string; /** Set when a program on this computer, not another file's assistant, sends the request to this file. */ from?: string }

/** What a file open in each Office application is called, for the permission questions. */
const FILE_KINDS: Record<string, string> = { excel: "workbook", word: "document", powerpoint: "presentation" };

export interface BridgeClientHandlers {
  onUserInput?(request: UserInputRequest, signal: AbortSignal, requestId: string): Promise<UserInputResponse>;
  onState(state: BridgeState, detail?: string): void;
  onHello(info: { sessionToken: string; serverTime: string; addinBuildId?: string; autoApproveAllowed: boolean; toolSchemas?: "full" | "lazy" }): void;
  onProviderStatus(message: ProviderStatusMessage): void;
  onProviderEvent(event: ProviderEvent): void;
  /** A picture of the assistant's browser; shown to the person only. */
  onBrowserFrame?(frame: BrowserFrameMessage): void;
  /** The bridge asks what this workbook is called now. Null when Excel cannot say. */
  readWorkbookName?(): Promise<string | null>;
  /** The workbooks open with this add-in changed (one opened, closed or renamed). The current file is first. */
  onConnectedFiles?(files: ConnectedFile[]): void;
  /** The kit wrote a progress line of a test run (see protocol/autotest.ts). */
  onAutotestEvent?(run: string, event: import("../../protocol/src/autotest.js").AutotestEvent): void;
  /** Another file's chat asked this workbook to show a range. Reject with the reason when it cannot. */
  goTo?(target: { sheet?: string; address: string }): Promise<void>;
  /** Another workbook's assistant asked this one to do something. Run it as a turn, or call declineDelegation. */
  onDelegatedPrompt?(request: DelegatedPromptMessage): void;
  onError(message: string): void;
  /** A tool request from the bridge finished running in this workbook. */
  onToolExecuted?(tool: string, args: unknown, result: ToolResult, context: { callId: string; requestId: string }): void;
}

const MAX_BACKOFF_MS = 15_000;

/**
 * Owns the task pane side of the bridge protocol: handshake, reconnect, tool
 * execution and outbound messages. It never talks to a CLI directly.
 */
/** Excel works on one thing at a time, so changes to the file queue up here whichever client sends them. */
let writeChain: Promise<unknown> = Promise.resolve();
function serialWrite<T>(work: () => Promise<T>): Promise<T> {
  const result = writeChain.then(work, work);
  writeChain = result.catch(() => undefined);
  return result;
}

export class BridgeClient {
  private ws: WebSocket | null = null;
  private reconnectAttempt = 0;
  private reconnectTimer: number | null = null;
  private closedByUser = false;
  private workbookConnectionId = randomId();
  private sessionToken: string | null = null;
  private permissionMode: PermissionMode = "ask";
  /** False when the admin policy turns Auto off: every change is then asked, whatever the picker says. */
  private autoApproveAllowed = true;
  private readonly operations = new Set<AbortController>();
  private readonly approvals = new Set<() => void>();
  private readonly questions = new Map<string, { requestId: string; controller: AbortController }>();

  constructor(
    private readonly handlers: BridgeClientHandlers,
    private readonly url: string = defaultUrl(),
  ) {}

  get connected(): boolean {
    return this.ws?.readyState === WebSocket.OPEN;
  }

  setPermissionMode(mode: PermissionMode): void {
    this.permissionMode = mode;
  }

  connect(): void {
    this.closedByUser = false;
    this.workbookConnectionId = randomId();
    this.setState("connecting");
    try {
      this.ws = new WebSocket(this.url);
    } catch (error) {
      this.handlers.onError(`cannot open bridge socket: ${String(error)}`);
      this.scheduleReconnect();
      return;
    }

    this.ws.onopen = () => {
      this.reconnectAttempt = 0;
      this.send({
        type: "hello",
        protocolVersion: PROTOCOL_VERSION,
        workbookConnectionId: this.workbookConnectionId,
        clientInfo: {
          host: detectHost(),
          platform: Office.context?.platform ? String(Office.context.platform) : null,
          locale: Office.context?.displayLanguage ?? null,
          ...((window as { __EXCEL_PARTNER_STANDALONE__?: boolean }).__EXCEL_PARTNER_STANDALONE__ ? { standalone: true } : {}),
        },
      });
    };

    this.ws.onmessage = (event) => void this.onMessage(String(event.data));
    this.ws.onerror = () => {
      /* handled by onclose */
    };
    this.ws.onclose = () => {
      this.closeQuestions();
      this.setState("closed");
      if (!this.closedByUser) this.scheduleReconnect();
    };
  }

  disconnect(): void {
    this.closeQuestions();
    this.closedByUser = true;
    if (this.reconnectTimer !== null) window.clearTimeout(this.reconnectTimer);
    this.ws?.close(1000, "task_pane_closed");
    this.ws = null;
    this.setState("closed");
  }

  /** This pane cannot take a request another workbook's assistant sent. */
  declineDelegation(delegationId: string, reason: string): void {
    this.send({ type: "delegation_declined", delegationId, reason: reason.slice(0, 200) });
  }

  /** The list of connected files is about to be looked at: have the bridge read every workbook's name again and resend it. */
  refreshConnectedFiles(): void {
    this.send({ type: "refresh_connected_files" });
  }

  /** Tell the bridge what this workbook is called, so other open workbooks can list it. Safe to call before connecting. */
  sendWorkbookInfo(name: string): void {
    const trimmed = name.trim();
    if (trimmed) this.send({ type: "workbook_info", name: trimmed.slice(0, 255) });
  }

  setProvider(provider: ProviderId): void {
    this.send({ type: "set_provider", provider });
  }

  /** Say what the next prompt will run with, so the bridge opens the provider's CLI now instead of when the prompt arrives. */
  prepare(settings: { model: string | null; effort: "low" | "medium" | "high"; chatSessionId?: string; resumeSessionId?: string; capabilities: ToolCapabilities }): void {
    this.send({ type: "prepare", ...settings });
  }

  sendPrompt(requestId: string, prompt: string, selection: PromptSelectionSnapshot | null, context?: string, attachmentIds?: string[], model?: string | null, referencePaths?: string[], effort: "low" | "medium" | "high" = "medium", chatSessionId?: string, resumeSessionId?: string, capabilities?: ToolCapabilities, command?: boolean, delegationId?: string): void {
    this.send({ type: "prompt", requestId, prompt, selection, chatSessionId, resumeSessionId, capabilities, command, model: model ?? null, effort, ...(delegationId ? { delegationId } : {}), ...(context ? { context } : {}), ...(attachmentIds?.length ? { attachmentIds } : {}), ...(referencePaths?.length ? { referencePaths } : {}) });
  }

  async mcpRequest<T>(method = "GET", body?: unknown): Promise<T> {
    return this.sessionFetch<T>("/session/mcp", { method, ...(body ? { body: JSON.stringify(body) } : {}) });
  }

  async listCommands(provider: ProviderId): Promise<import("../../protocol/src/commands.js").ProviderCommand[]> {
    const result = await this.sessionFetch<{ commands: import("../../protocol/src/commands.js").ProviderCommand[] }>(`/session/commands?provider=${encodeURIComponent(provider)}`);
    return result.commands;
  }

  /** `resolve`: the usage is being shown to the user, so a CLI that only reports it on request is asked now. */
  async usageSummaries(sessionId?: string, resolve = false): Promise<import("../../protocol/src/index.js").UsageSummary[]> {
    const query = [sessionId ? `sessionId=${encodeURIComponent(sessionId)}` : "", resolve ? "resolve=1" : ""].filter(Boolean).join("&");
    const data = await this.sessionFetch<{ sessions: import("../../protocol/src/index.js").UsageSummary[] }>(`/session/usage${query ? `?${query}` : ""}`);
    return data.sessions;
  }

  async uploadAttachment(file: File): Promise<UploadedAttachment> {
    if (!this.connected || !this.sessionToken) throw new Error("Bridge is not connected. Try again after reconnecting.");
    if (file.size > 30 * 1024 * 1024) throw new Error("File exceeds the 30 MB limit.");
    const response = await fetch("/session/attachment", {
      method: "POST",
      headers: { authorization: `Bearer ${this.sessionToken}`, "x-file-name": encodeURIComponent(file.name) },
      body: file,
    });
    const data = await response.json() as { id?: string; name?: string; kind?: "workbook" | "image" | "file"; path?: string; error?: string };
    if (!response.ok || !data.id || !data.name || !data.kind || !data.path) throw new Error(data.error ?? "Could not attach the file");
    return { id: data.id, name: data.name, kind: data.kind, path: data.path };
  }

  /** Installed and latest version, and how an update is going. `refresh` asks the npm registry again. */
  async updateInfo(refresh = false): Promise<import("./ui/update-panel.js").UpdateInfo> {
    return this.sessionFetch(`/session/update${refresh ? "?refresh=1" : ""}`);
  }

  /** Replace this installation with the latest release; the bridge stops and comes back by itself. */
  async startUpdate(): Promise<void> {
    await this.sessionFetch("/session/update", { method: "POST", body: "{}" });
  }

  async listWorkspaces(documentUrl: string, workbookName: string): Promise<{ roots: WorkspaceRoot[]; defaultError: string | null }> {
    const query = `?documentUrl=${encodeURIComponent(documentUrl)}&workbookName=${encodeURIComponent(workbookName)}`;
    return this.sessionFetch(`/session/workspaces${query}`);
  }

  async removeWorkspace(path: string): Promise<void> {
    await this.sessionFetch("/session/workspaces", { method: "DELETE", body: JSON.stringify({ path }) });
  }

  async listWorkspaceEntries(path: string): Promise<WorkspaceListing> {
    return this.sessionFetch(`/session/workspaces/entries?path=${encodeURIComponent(path)}`);
  }

  async attachWorkspaceFile(path: string): Promise<UploadedAttachment> {
    return this.sessionFetch("/session/workspaces/attach", { method: "POST", body: JSON.stringify({ path }) });
  }

  autotestOverview(): Promise<AutotestOverview> { return this.sessionFetch<AutotestOverview>("/session/autotest"); }
  async autotestAction(body: Record<string, unknown>): Promise<Record<string, unknown>> {
    return this.sessionFetch<Record<string, unknown>>("/session/autotest", { method: "POST", body: JSON.stringify(body) });
  }
  /** Send the open workbook so the kit can read it; the answer is where the bridge saved the copy. */
  async autotestUploadWorkbook(name: string, bytes: Uint8Array): Promise<string> {
    const data = await this.sessionFetch<{ saved: string }>(`/session/autotest?name=${encodeURIComponent(name)}`, { method: "PUT", body: bytes as BodyInit, headers: { "content-type": "application/octet-stream" } });
    return data.saved;
  }
  testingOverview(): Promise<TestingOverview> { return this.sessionFetch<TestingOverview>("/session/testing"); }
  async testingView(kind: "note" | "script", site: string, id: string): Promise<string> {
    const query = new URLSearchParams({ view: kind, site, ...(kind === "note" ? { name: id } : { caseId: id }) });
    const data = await this.sessionFetch<{ content: string }>(`/session/testing?${query}`);
    return data.content;
  }
  async testingAction(body: Record<string, unknown>): Promise<Record<string, unknown>> {
    return this.sessionFetch<Record<string, unknown>>("/session/testing", { method: "POST", body: JSON.stringify(body) });
  }
  async testingDelete(body: Record<string, unknown>): Promise<void> {
    await this.sessionFetch("/session/testing", { method: "DELETE", body: JSON.stringify(body) });
  }

  async listSavedReferences(): Promise<SavedReference[]> {
    const data = await this.sessionFetch<{ references: SavedReference[] }>("/session/references");
    return data.references;
  }

  async saveReference(input: { id?: string; path?: string; name: string; description: string }): Promise<void> {
    await this.sessionFetch("/session/references", { method: "POST", body: JSON.stringify(input) });
  }

  async removeReference(id: string): Promise<void> {
    await this.sessionFetch("/session/references", { method: "DELETE", body: JSON.stringify({ id }) });
  }

  async listTemplateSkills(): Promise<AvailableSkill[]> {
    const data = await this.sessionFetch<{ skills: AvailableSkill[] }>("/session/skill-templates");
    return data.skills;
  }

  async listModels(provider: ProviderId): Promise<ModelCatalog> {
    return this.sessionFetch(`/session/models?provider=${encodeURIComponent(provider)}`);
  }

  /** The account's plan limits as the provider's CLI reports them; null when it reports none. */
  async planUsage(provider: ProviderId): Promise<PlanUsage | null> {
    return (await this.sessionFetch<{ usage: PlanUsage | null }>(`/session/plan-usage?provider=${encodeURIComponent(provider)}`)).usage;
  }

  async listSkills(): Promise<InstalledSkill[]> {
    const data = await this.sessionFetch<{ skills: InstalledSkill[] }>("/session/skills");
    return data.skills;
  }

  async uploadSkill(file: File): Promise<void> {
    if (file.size > MAX_SKILL_UPLOAD_BYTES) throw new Error("Skill uploads must be 5 MB or smaller.");
    await this.sessionFetch("/session/skills", { method: "POST", body: file, headers: { "x-file-name": encodeURIComponent(file.name) } });
  }

  async removeSkill(name: string): Promise<void> {
    await this.sessionFetch("/session/skills", { method: "DELETE", body: JSON.stringify({ name }) });
  }

  async setSkillEnabled(name: string, enabled: boolean): Promise<void> {
    await this.sessionFetch("/session/skills", { method: "PATCH", body: JSON.stringify({ name, enabled }) });
  }

  async skillTextFiles(name: string): Promise<string[]> {
    return (await this.sessionFetch<{ files: string[] }>(`/session/skills?name=${encodeURIComponent(name)}`)).files;
  }

  async systemPrompt(): Promise<SkillTextFile> {
    return { file: "System prompt", ...await this.sessionFetch<{ content: string; revision: string }>("/session/system-prompt") };
  }

  async saveSystemPrompt(content: string | null, revision: string): Promise<SkillTextFile> {
    return { file: "System prompt", ...await this.sessionFetch<{ content: string; revision: string }>("/session/system-prompt", { method: "PUT", body: JSON.stringify({ content, revision }) }) };
  }

  async readSkillText(name: string, file: string): Promise<SkillTextFile> {
    return (await this.sessionFetch<{ document: SkillTextFile }>(`/session/skills?name=${encodeURIComponent(name)}&file=${encodeURIComponent(file)}`)).document;
  }

  async saveSkillText(name: string, document: SkillTextFile): Promise<SkillTextFile> {
    return (await this.sessionFetch<{ document: SkillTextFile }>("/session/skills", { method: "PUT", body: JSON.stringify({ name, ...document }) })).document;
  }

  /** `fresh` (GET) drops the result of an earlier finished sign-in, so a re-opened screen starts from the beginning. `choice` (POST) names the account for providers that list them. */
  async providerLogin(method: "GET" | "POST" | "DELETE" = "GET", provider: ProviderId = DEFAULT_PROVIDER, options: { fresh?: boolean; choice?: LoginChoice } = {}): Promise<ProviderLoginStatus> {
    return this.sessionFetch(`/session/provider-login?provider=${encodeURIComponent(provider)}${options.fresh && method === "GET" ? "&fresh=1" : ""}`,
      { method, ...(method === "POST" && options.choice ? { body: JSON.stringify(options.choice) } : {}) });
  }

  /** The accounts a provider lets the person choose from. The first call can take a few seconds. */
  async loginAccounts(provider: ProviderId): Promise<LoginAccount[]> {
    return (await this.sessionFetch<{ accounts: LoginAccount[] }>(`/session/provider-login?provider=${encodeURIComponent(provider)}&accounts=1`)).accounts;
  }

  async providerAccount(provider: ProviderId, signal: AbortSignal): Promise<ProviderAccountInfo | null> {
    return (await this.sessionFetch<{ info: ProviderAccountInfo | null }>(
      `/session/provider-login?provider=${encodeURIComponent(provider)}&details=1`, { signal })).info;
  }

  /** Signs the provider out. `accountId` names the account for providers that list them. */
  async providerLogout(provider: ProviderId, accountId?: string): Promise<void> {
    await this.sessionFetch(`/session/provider-logout?provider=${encodeURIComponent(provider)}`, { method: "POST", body: JSON.stringify(accountId ? { accountId } : {}) });
  }

  /** Changes one of the settings the AI provider's CLI offers for this chat's open session; returns the options as they now stand. */
  async setProviderOption(id: string, value: string): Promise<import("../../protocol/src/provider-options.js").ProviderOption[]> {
    return (await this.sessionFetch<{ options: import("../../protocol/src/provider-options.js").ProviderOption[] }>("/session/provider-option", { method: "POST", body: JSON.stringify({ id, value }) })).options;
  }

  async submitProviderLoginCode(provider: ProviderId, code: string): Promise<ProviderLoginStatus> {
    return this.sessionFetch(`/session/provider-login?provider=${encodeURIComponent(provider)}`, { method: "PUT", body: JSON.stringify({ code }) });
  }

  historyList(offset = 0, limit = 40): Promise<HistoryPage> { return this.sessionFetch(`/session/history?offset=${offset}&limit=${limit}`); }
  historyPage(id: string, offset = 0, limit = 100): Promise<HistoryTranscript> { return this.sessionFetch(`/session/history?view=chat&id=${encodeURIComponent(id)}&offset=${offset}&limit=${limit}`); }
  historyStats(): Promise<HistoryStats> { return this.sessionFetch("/session/history?view=stats"); }
  historySave(input: HistorySave, keepalive = false): Promise<HistoryAck> {
    const body = JSON.stringify({ action: "save", ...input });
    // Browsers cap keepalive requests at 64 KiB (at most 3 bytes per character here). A longer chat is not lost when the pane
    // closes: its copy waits in the outbox and is sent the next time the pane opens.
    return this.sessionFetch("/session/history", { method: "POST", body, keepalive: keepalive && body.length <= 20_000 });
  }
  historyImport(sessions: StoredSession[]): Promise<{ imported: number }> { return this.sessionFetch("/session/history", { method: "POST", body: JSON.stringify({ action: "import", sessions }) }); }
  historyDelete(id?: string): Promise<HistoryStats> { return this.sessionFetch(`/session/history${id ? `?id=${encodeURIComponent(id)}` : ""}`, { method: "DELETE" }); }
  /** Conversations the provider's own tools (terminal, VS Code) saved on this computer. */
  externalSessions(provider: string): Promise<{ sessions: import("../../protocol/src/external-sessions.js").ExternalSessionSummary[] }> { return this.sessionFetch(`/session/external?provider=${encodeURIComponent(provider)}`); }
  /** Saves one of them in History, ready to continue; `id` is that chat's History id. */
  importExternalSession(provider: string, id: string): Promise<{ id: string; existing: boolean }> { return this.sessionFetch("/session/external", { method: "POST", body: JSON.stringify({ provider, id }) }); }
  historyExport(): Promise<{ sessions: StoredSession[] }> { return this.sessionFetch("/session/history?view=export"); }

  async systemInfo(): Promise<import("./ui/system-panel.js").SystemInfo> { return this.sessionFetch("/session/system"); }
  async systemAction(action: string, provider?: ProviderId, version?: string): Promise<void> {
    await this.sessionFetch("/session/system", { method: "POST", body: JSON.stringify({ action, provider, version }) });
  }
  async systemDiagnostics(options: { provider?: ProviderId; probe?: boolean; mcp?: boolean } = {}): Promise<import("./ui/system-panel.js").DiagnosticReport> {
    const query = new URLSearchParams({ diagnostics: "1", ...(options.provider ? { provider: options.provider } : {}), ...(options.probe ? { probe: "1" } : {}), ...(options.mcp ? { mcp: "1" } : {}) });
    return this.sessionFetch(`/session/system?${query}`);
  }

  async listSkillTemplates(skill: string): Promise<SkillTemplate[]> {
    const data = await this.sessionFetch<{ templates: SkillTemplate[] }>(`/session/skill-templates?skill=${encodeURIComponent(skill)}`);
    return data.templates;
  }

  async addSkillTemplate(skill: string, file: File): Promise<SkillTemplate> {
    const data = await this.sessionFetch<{ template: SkillTemplate }>("/session/skill-templates", {
      method: "POST", body: file, headers: { "x-skill-name": encodeURIComponent(skill), "x-file-name": encodeURIComponent(file.name) },
    });
    return data.template;
  }

  async deleteSkillTemplate(skill: string, name: string): Promise<void> {
    await this.sessionFetch("/session/skill-templates", { method: "DELETE", body: JSON.stringify({ skill, name }) });
  }

  /**
   * Show a range in another open workbook (its window comes to the front). The bridge finds that file by name and asks its pane.
   * Rejects with the reason: the file is not open, or it has no such sheet.
   */
  async goToFile(target: { file: string; sheet?: string; address: string }): Promise<void> {
    const answer = await this.sessionFetch<{ ok: boolean; error?: string }>("/session/go-to", { method: "POST", body: JSON.stringify(target) });
    if (!answer.ok) throw new Error(answer.error ?? "That file could not show the range.");
  }

  private async sessionFetch<T>(url: string, options: RequestInit = {}): Promise<T> {
    if (!this.connected || !this.sessionToken) throw new Error("Bridge is not connected. Try again after reconnecting.");
    const response = await fetch(url, {
      ...options,
      headers: { authorization: `Bearer ${this.sessionToken}`, ...(typeof options.body === "string" ? { "content-type": "application/json" } : {}), ...options.headers },
      cache: "no-store",
    });
    const data = await response.json() as T & { error?: string; code?: string };
    if (!response.ok) throw Object.assign(new Error(data.error ?? `Workspace request failed (HTTP ${response.status})`), { code: data.code });
    return data;
  }

  cancel(requestId: string): void {
    this.closeQuestions(requestId);
    this.send({ type: "cancel", requestId });
  }

  queuePrompt(requestId: string, id: string, prompt: string, referencePaths: string[], attachmentIds: string[]): void {
    this.send({ type: "followup", requestId, id, prompt, referencePaths, attachmentIds });
  }

  /* ----------------------------------------------------------------------- */

  private async onMessage(raw: string): Promise<void> {
    let message: ServerMessage;
    try {
      message = decodeServerMessage(raw);
    } catch (error) {
      this.handlers.onError(`bad message from bridge: ${String(error)}`);
      return;
    }

    switch (message.type) {
      case "hello_ok":
        this.sessionToken = message.sessionToken;
        this.autoApproveAllowed = message.policy?.allowAutoApprove !== false;
        this.setState("open");
        this.handlers.onHello({
          sessionToken: message.sessionToken,
          serverTime: message.serverTime,
          addinBuildId: message.addinBuildId,
          autoApproveAllowed: this.autoApproveAllowed,
          toolSchemas: message.toolSchemas,
        });
        return;
      case "hello_error":
        this.handlers.onError(`bridge rejected connection: ${message.message}`);
        this.closedByUser = true;
        this.ws?.close();
        return;
      case "provider_status":
        this.handlers.onProviderStatus(message);
        return;
      case "tool_request":
        await this.handleToolRequest(message);
        return;
      case "user_input_closed":
        this.questions.get(message.callId)?.controller.abort();
        return;
      case "ping":
        this.send({ type: "pong", nonce: message.nonce });
        return;
      case "browser_frame":
        this.handlers.onBrowserFrame?.(message);
        return;
      case "connected_files":
        this.handlers.onConnectedFiles?.(message.files);
        return;
      case "delegated_prompt":
        this.handlers.onDelegatedPrompt?.(message);
        return;
      case "autotest_event":
        this.handlers.onAutotestEvent?.(message.run, message.event);
        return;
      default:
        if (message.type === "turn_finished") this.closeQuestions(message.requestId);
        this.handlers.onProviderEvent(message);
        return;
    }
  }

  private async handleToolRequest(message: ToolRequestMessage): Promise<void> {
    if (message.tool === "__request_user_input") {
      const socket = this.ws;
      const controller = new AbortController();
      this.questions.set(message.callId, { requestId: message.requestId, controller });
      const timer = window.setTimeout(() => controller.abort(), message.timeoutMs);
      let response = CANCELLED_USER_INPUT;
      try {
        response = await this.handlers.onUserInput?.(UserInputRequestSchema.parse(message.args), controller.signal, message.requestId) ?? response;
      } catch { /* Invalid, disconnected or dismissed questions are cancelled, never auto-answered. */ }
      finally {
        window.clearTimeout(timer);
        this.questions.delete(message.callId);
      }
      if (socket === this.ws) this.send({ type: "tool_result", callId: message.callId,
        result: { ok: true, data: controller.signal.aborted ? CANCELLED_USER_INPUT : response } });
      return;
    }
    if (message.tool === GO_TO_REQUEST) {
      // A link followed in another file's chat. It only moves the selection: no card, no change record, no permission prompt.
      let result: ToolResult = { ok: true, data: {} };
      try {
        const { sheet, address } = (message.args ?? {}) as { sheet?: unknown; address?: unknown };
        if (typeof address !== "string" || !address || (sheet !== undefined && typeof sheet !== "string")) throw new Error("A sheet name and a range are needed.");
        await this.handlers.goTo?.({ ...(sheet ? { sheet } : {}), address });
        if (!this.handlers.goTo) result = { ok: false, error: { code: "unsupported", message: "This pane cannot show a range." } };
      } catch (error) {
        result = { ok: false, error: { code: "office_error", message: error instanceof Error ? error.message : String(error) } };
      }
      this.send({ type: "tool_result", callId: message.callId, result });
      return;
    }
    if (message.tool === WORKBOOK_NAME_REQUEST) {
      // Not a workbook tool: no card, no change record. If Excel cannot say, the bridge keeps the name it has.
      let name: string | null = null;
      try { name = await this.handlers.readWorkbookName?.() ?? null; } catch { /* keep null */ }
      this.send({ type: "tool_result", callId: message.callId, result: { ok: true, data: { name } } });
      return;
    }
    const controller = new AbortController();
    this.operations.add(controller);
    const run = (name: string, input: unknown): Promise<ToolResult> => controller.signal.aborted
      ? Promise.resolve({ ok: false, error: { code: "cancelled", message: "The request ended before this change could run." } })
      : activeHost().execute(name, input, controller.signal);
    // Changes to the file run one at a time, so two big writes never hit Excel together. Reads run straight away.
    const execute = (name: string, input: unknown): Promise<ToolResult> => activeHost().writeTools.has(name) ? serialWrite(() => run(name, input)) : run(name, input);
    // The admin policy can turn Auto off; then everything is asked, as in Ask mode.
    const auto = this.autoApproveAllowed && this.permissionMode === "auto";
    const result = message.tool === "__authorize_mcp"
      ? { ok: true as const, data: { approved: auto || await this.askPermission("Allow external MCP tool?", "This tool can access external services or local files.", "Allow", message.timeoutMs, JSON.stringify(message.args, null, 2)) } }
      : message.tool === "__authorize_provider_tool"
      ? { ok: true as const, data: { approved: auto || await this.askPermission(
        "Allow OpenCode tool?", "OpenCode requests permission to run this tool on your computer.", "Allow tool", message.timeoutMs,
        JSON.stringify(message.args, null, 2).slice(0, 8000)) } }
      : message.tool === "__authorize_skill_edit"
      ? { ok: true as const, data: { approved: auto || await this.askPermission("Update installed skill?",
        `Save changes to /${(message.args as { name: string }).name}/${(message.args as { file: string }).file}?`, "Save skill", message.timeoutMs,
        (message.args as { content: string }).content.slice(0, 8000)) } }
      : message.tool === "__authorize_browser"
      ? { ok: true as const, data: { approved: auto || await this.askPermission("Allow browser action?",
        "Playwright will perform this action in a separate browser on this computer.", "Allow browser action", message.timeoutMs,
        JSON.stringify(message.args, null, 2).slice(0, 8000)) } }
      : message.tool === "__authorize_python"
      ? auto ? { ok: true as const, data: { approved: true } }
        : { ok: true as const, data: { approved: await this.askPermission("Run Python on this computer?",
          "The assistant will run Python on your computer with your user permissions, including access to files and the network. Selected file copies and generated files use a temporary working folder.",
          "Run Python", message.timeoutMs, (message.args as { code: string }).code.slice(0, 8000)) } }
      : message.tool === "__authorize_skill_script"
      ? await authorizeSkillScript(auto ? "auto" : "ask", message.args as RunSkillScriptInput,
        (detail, target) => this.askPermission("Allow skill script?", detail, "Run script", message.timeoutMs, target))
      : message.tool === "__authorize_site_knowledge"
      ? await this.authorizeSiteKnowledge(message.args as SiteKnowledgeApproval, message.timeoutMs)
      : message.tool === "__authorize_connected_file"
      ? { ok: true as const, data: { approved: auto || await this.authorizeConnectedFile(message.args as ConnectedFileApproval, message.timeoutMs) } }
      : message.tool === "__authorize_test_browser"
      ? await this.authorizeTestBrowser(message.args as TestBrowserApproval, message.timeoutMs)
      : message.tool === "__authorize_image_url"
      ? { ok: true as const, data: { approved: auto || await this.askPermission("Download a picture?",
        "The assistant wants to download this picture from the internet and put it into your file. Only the address is requested; nothing from your file is sent.",
        "Download picture", message.timeoutMs, String((message.args as { url?: unknown }).url ?? "").slice(0, 2000)) } }
      : message.tool === "__authorize_reference_path"
      ? auto
        ? { ok: true as const, data: { approved: true } }
        : await this.askReferencePermission(message.args as { path: string; resolvedPath?: string }, message.timeoutMs)
      : await executeWithPermission(
        message.tool,
        message.args,
        this.autoApproveAllowed ? this.permissionMode : "ask",
        execute,
        (detail) => this.askPermission(`Allow ${activeHost().noun} change?`, detail, "Allow change", message.timeoutMs,
          approvalDetail(message.args)),
      );
    this.operations.delete(controller);
    this.send({ type: "tool_result", callId: message.callId, result });
    if (!message.tool.startsWith("__authorize_")) this.handlers.onToolExecuted?.(message.tool, message.args, result, { callId: message.callId, requestId: message.requestId });
  }

  private closeQuestions(requestId?: string): void {
    for (const controller of this.operations) controller.abort();
    for (const cancel of [...this.approvals]) cancel();
    for (const question of this.questions.values()) {
      if (!requestId || question.requestId === requestId) question.controller.abort();
    }
  }

  /** Reading another open file, or sending its assistant a request (which may change that file). Auto mode allows both. */
  private authorizeConnectedFile(args: ConnectedFileApproval, timeoutMs: number): Promise<boolean> {
    const name = String(args.name ?? "").slice(0, 300);
    const kind = FILE_KINDS[String(args.host ?? "excel")] ?? "file";
    if (args.action === "message") {
      // The person must see every character that is sent: show all of it, and refuse what cannot be shown whole.
      const text = String(args.text ?? "");
      if (text.length > MAX_DELEGATED_TEXT) return Promise.resolve(false);
      if (args.from) {
        return this.askPermission("Let a terminal assistant work in this file?",
          `${String(args.from).slice(0, 80)} wants this ${kind}'s assistant to do the request below. It works here with this ${kind}'s own tools and permission setting, and what it does can include changing this ${kind}.`,
          "Allow request", timeoutMs, `${name}\n\n${text}`);
      }
      return this.askPermission("Send a request to another file?",
        `The assistant wants the assistant of another open ${kind} to do this. It works in that file with that file's own tools and permission setting, so changes may be approved in that window. What it does can include changing that file.`,
        "Send request", timeoutMs, `${name}\n\n${text}`);
    }
    return this.askPermission("Let the assistant read another file?",
      `The assistant wants to read another ${kind} open with this add-in. It can only read it, never change it. What it reads is sent to your AI provider like the rest of this chat.`,
      "Allow read", timeoutMs, name);
  }

  /** Notes about a system steer later sessions, so the text is shown and asked about in Auto mode too. */
  private async authorizeSiteKnowledge(args: SiteKnowledgeApproval, timeoutMs: number): Promise<ToolResult> {
    const { title, detail, confirm, target } = describeSiteKnowledgeApproval(args);
    return { ok: true, data: { approved: await this.askPermission(title, detail, confirm, timeoutMs, target) } };
  }

  /** Which sites the test browser may reach. Asked every time, even in Auto mode: this list is the only fence around it. */
  private async authorizeTestBrowser(args: TestBrowserApproval, timeoutMs: number): Promise<ToolResult> {
    const { title, detail, confirm, target } = describeTestBrowserApproval(args);
    return { ok: true, data: { approved: await this.askPermission(title, detail, confirm, timeoutMs, target) } };
  }

  private askReferencePermission(args: { path: string; resolvedPath?: string }, timeoutMs: number): Promise<ToolResult> {
    return this.askPermission(
      "Allow read access?",
      "Allow the assistant to read this file for this chat. This grants read access to this file only.",
      "Allow read",
      timeoutMs,
      args.resolvedPath ?? args.path,
    ).then((approved) => ({ ok: true, data: { approved } }));
  }

  private askPermission(titleText: string, detail: string, allowText: string, timeoutMs: number, path?: string): Promise<boolean> {
    return new Promise((resolve) => {
      const overlay = document.createElement("div");
      overlay.className = "permission-overlay";
      overlay.setAttribute("role", "dialog");
      overlay.setAttribute("aria-modal", "true");
      overlay.setAttribute("aria-label", titleText);
      const box = document.createElement("div");
      box.className = "permission-dialog";
      const title = document.createElement("h2");
      title.textContent = titleText;
      const explanation = document.createElement("p");
      explanation.textContent = detail;
      const actions = document.createElement("div");
      actions.className = "permission-actions";
      const deny = document.createElement("button");
      deny.type = "button";
      deny.textContent = "Deny";
      const allow = document.createElement("button");
      allow.type = "button";
      allow.textContent = allowText;
      actions.append(deny, allow);
      box.append(title, explanation);
      if (path) {
        const target = document.createElement("code");
        target.textContent = path;
        box.append(target);
      }
      box.append(actions);
      overlay.append(box);
      document.body.append(overlay);
      const finish = (approved: boolean) => {
        window.clearTimeout(timer);
        this.approvals.delete(cancel);
        overlay.remove();
        resolve(approved);
      };
      const cancel = () => finish(false);
      this.approvals.add(cancel);
      const timer = window.setTimeout(cancel, Math.max(1000, timeoutMs - 1000));
      deny.addEventListener("click", () => finish(false), { once: true });
      allow.addEventListener("click", () => finish(true), { once: true });
      deny.focus();
    });
  }

  private send(message: Parameters<typeof encodeMessage>[0]): void {
    if (!this.connected) return;
    this.ws!.send(encodeMessage(message));
  }

  private setState(state: BridgeState, detail?: string): void {
    this.handlers.onState(state, detail);
  }

  private scheduleReconnect(): void {
    const delay = Math.min(500 * 2 ** this.reconnectAttempt, MAX_BACKOFF_MS);
    this.reconnectAttempt++;
    this.reconnectTimer = window.setTimeout(() => this.connect(), delay);
  }
}

function defaultUrl(): string {
  const scheme = window.location.protocol === "https:" ? "wss" : "ws";
  return `${scheme}://${window.location.host}/ws`;
}

export function randomId(bytes_ = 16): string {
  const bytes = new Uint8Array(bytes_);
  crypto.getRandomValues(bytes);
  return [...bytes].map((b) => b.toString(16).padStart(2, "0")).join("");
}
