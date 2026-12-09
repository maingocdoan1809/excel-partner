import spawn from "cross-spawn";
import { randomUUID } from "node:crypto";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { createInterface } from "node:readline";
import type {
  ProviderCapabilities,
  ProviderConnectionStatus,
  ProviderEvent,
  ProviderId,
} from "../../../protocol/src/index.js";
import { BaseCliAdapter, cliEnvironment, execCli, type CliProbe } from "../base.js";
import type { CliLoginSpec } from "../login.js";
import type { ProviderAccountInfo } from "../../../protocol/src/provider-login.js";
import type { TerminalAgentSpec } from "../terminal-agent.js";
import { buildTurnPrompt, SYSTEM_PROMPT } from "../prompt.js";
import { MCP_SERVER_NAME, type McpEndpoint, type ProviderModelCatalog, type SendTurnInput, type StartSessionContext } from "../types.js";
import { ensureWorkspaceDir } from "../workspace.js";
import { claudeTitle, validNativeId } from "../session-metadata.js";
import { importClaudeSession, listClaudeSessions } from "./external.js";
import { answerClaudeQuestion, type RequestUserInput } from "../user-input.js";
import { cachedCommands, normalizeCommands } from "../commands.js";
import { discoverClaudeCommands } from "../command-discovery.js";
import { ClaudeProcess } from "./process.js";
import { parseClaudeUsage } from "./plan-usage.js";
import { trackProcess } from "../process-registry.js";
import { AsyncQueue } from "../async-queue.js";

interface ClaudeSession {
  requestUserInput?: RequestUserInput;
  mcp: McpEndpoint;
  /** Path of the 0600 MCP config file holding the session token. */
  mcpConfigPath: string;
  /** Conversation id; becomes resumable when the CLI confirms initialization. */
  conversationId: string;
  resumable: boolean;
  process: ClaudeProcess;
  active: ClaudeTurn | null;
  /** The CLI re-emits the messages it takes (`--replay-user-messages`): needed to hand it a message during a turn. */
  replaysMessages: boolean;
  /** The model the process runs with now (null: the CLI's default). It changes in place, from the next turn on. */
  model: string | null;
  /** The reasoning effort it runs with now. It changes in place too. */
  effort: string;
}

function withoutEffortLevel(env: NodeJS.ProcessEnv): NodeJS.ProcessEnv {
  const { CLAUDE_CODE_EFFORT_LEVEL: _pinned, ...rest } = env;
  return rest;
}

interface ClaudeTurn {
  input: SendTurnInput;
  queue: AsyncQueue<ProviderEvent>;
  translator: ClaudeStreamTranslator;
  questions: Map<string, AbortController>;
  interruptSent: boolean;
  interruptController: AbortController;
  /**
   * Messages the person sent during the turn that the CLI has not yet taken (it re-emits each one, by uuid, when it does).
   * One that arrives after the CLI's last step runs as a turn of its own right after this one, so this turn stays open
   * for it instead of ending at the first result.
   */
  steered: Set<string>;
  steerTimer?: ReturnType<typeof setTimeout>;
}

/** How long a finished turn waits for the CLI to take a message that is still queued before it gives up on it. */
const STEER_PICKUP_MS = 15_000;

/** Shape of one entry in the CLI's `initialize` control response (`models`). */
interface ClaudeModelInfo { value?: unknown; displayName?: unknown; description?: unknown; resolvedModel?: unknown }

/** Turn the CLI's own model list (the one behind `/model`) into the picker catalog. */
export function parseClaudeModels(models: unknown): ProviderModelCatalog | null {
  if (!Array.isArray(models)) return null;
  const seen = new Set<string>();
  const out: ProviderModelCatalog["models"] = [];
  let defaultModelId: string | null = null;
  for (const item of models as ClaudeModelInfo[]) {
    if (typeof item?.value !== "string" || !item.value || seen.has(item.value)) continue;
    seen.add(item.value);
    if (item.value === "default") {
      if (typeof item.resolvedModel === "string") defaultModelId = item.resolvedModel;
      continue; // the picker already has its own "Default" entry
    }
    const display = typeof item.displayName === "string" && item.displayName ? item.displayName : item.value;
    // Some accounts report only "Sonnet" as displayName and keep the version in the
    // description ("Sonnet 5.5 · Efficient for routine tasks"). Prefer that lead-in.
    const lead = typeof item.description === "string" ? item.description.split(" · ")[0]!.trim() : "";
    out.push({ id: item.value, name: lead.toLowerCase().startsWith(display.toLowerCase()) && lead.length <= 40 ? lead : display });
  }
  return out.length ? { models: out, defaultModelId } : null;
}

const MCP_PREFIX = `mcp__${MCP_SERVER_NAME}__`;

/**
 * Claude Code CLI.
 *
 * One persistent stream-json process per session. Each result completes one
 * turn; stdin stays open for the next prompt. Resume is only used when opening
 * an existing conversation. Interrupt cancels a turn without closing its runtime.
 */
export class ClaudeAdapter extends BaseCliAdapter {
  private readonly commandCatalog = cachedCommands(() => discoverClaudeCommands(this.command, this.env, ensureWorkspaceDir()));
  async listCommands() {
    const commands = await this.commandCatalog();
    return commands.some(command => command.name === "skills") ? commands : [...commands, ...normalizeCommands([
      { name: "skills", description: "Browse Claude commands and skills", inputHint: "list | <name> <request>" },
    ])];
  }
  async sessionTitle(id: string): Promise<string | undefined> { return claudeTitle(id, ensureWorkspaceDir(), this.env); }
  listExternalSessions() { return listClaudeSessions(this.sessionHomes.source); }
  importExternalSession(id: string) { return importClaudeSession(this.sessionHomes, id); }
  /**
   * Ask the CLI itself: the `initialize` control request of the stream-json
   * protocol returns the same account-filtered model list as `/model`
   * (exact versions such as "Sonnet 5" and "Sonnet 5.5"). No model call is made.
   * Falls back to the three basic aliases if the CLI cannot answer.
   */
  async listModels(): Promise<ProviderModelCatalog> {
    const fallback: ProviderModelCatalog = {
      models: [
        { id: "sonnet", name: "Sonnet (latest)" },
        { id: "opus", name: "Opus (latest)" },
        { id: "haiku", name: "Haiku (latest)" },
      ],
      defaultModelId: null,
    };
    try { return (await this.queryModels()) ?? fallback; } catch { return fallback; }
  }

  private queryModels(timeoutMs = 20_000): Promise<ProviderModelCatalog | null> {
    return new Promise((resolve) => {
      const child = spawn(this.command, [
        "-p", "--input-format", "stream-json", "--output-format", "stream-json", "--verbose",
        "--setting-sources", "project", "--tools", "", "--disable-slash-commands",
      ], { cwd: ensureWorkspaceDir(), env: this.env, windowsHide: true, stdio: ["pipe", "pipe", "ignore"] });
      trackProcess(child);
      let done = false;
      const finish = (value: ProviderModelCatalog | null) => {
        if (done) return;
        done = true;
        clearTimeout(timer);
        child.kill();
        resolve(value);
      };
      const timer = setTimeout(() => finish(null), timeoutMs);
      child.on("error", () => finish(null));
      child.on("exit", () => finish(null));
      createInterface({ input: child.stdout! }).on("line", (line) => {
        try {
          const message = JSON.parse(line) as { type?: string; response?: { request_id?: string; response?: { models?: unknown } } };
          if (message.type === "control_response" && message.response?.request_id === "models") finish(parseClaudeModels(message.response.response?.models));
        } catch { /* not JSON */ }
      });
      child.stdin!.on("error", () => finish(null));
      child.stdin!.write(JSON.stringify({ type: "control_request", request_id: "models", request: { subtype: "initialize" } }) + "\n");
    });
  }
  readonly id: ProviderId = "claude";
  static readonly login: CliLoginSpec = {
    name: "Claude", args: ["auth", "login"], pasteBack: true,
    find(output) {
      const link = /(https:\/\/claude\.(?:com|ai)\/\S+)\s/.exec(output);
      return link ? { uri: link[1]!, code: null } : null;
    },
    instructions: "Sign in on the Claude page, then paste the code it shows below.",
  };

  static readonly logoutArgs = ["auth", "logout"];

  /** `claude mcp add --scope user`: available in every folder the person works in. */
  static readonly terminal: TerminalAgentSpec = {
    command: "claude", label: "Claude Code", client: /claude/i,
    add: server => ["mcp", "add", "--scope", "user", server.name, ...Object.entries(server.env).flatMap(([key, value]) => ["-e", `${key}=${value}`]), "--", server.command, ...server.args],
    remove: name => ["mcp", "remove", "--scope", "user", name],
  };

  static readonly capabilities: ProviderCapabilities = {
    streaming: true,
    cancel: true,
    sessionResume: true,
    mcp: true,
    nativeWebSearch: true,
    explicitToolNames: false,
    credits: false,
    loginKind: "browser",
    logout: true,
    liveModel: true,
    liveEffort: true,
    importSessions: true,
    planUsage: true,
  };
  readonly capabilities = ClaudeAdapter.capabilities;

  private readonly sessions = new Map<string, ClaudeSession>();

  protected probe(): CliProbe {
    return {
      command: this.command,
      versionArgs: ["--version"],
      installHint: "npm install -g @anthropic-ai/claude-code",
      loginHint: "claude",
    };
  }

  private get command(): string {
    return this.env.CLAUDE_BIN ?? "claude";
  }

  protected override async checkLogin(
    command: string,
  ): Promise<{ status: ProviderConnectionStatus; hint: string | null }> {
    if ((await this.readAuth(command))?.loggedIn || this.env.ANTHROPIC_API_KEY) return { status: "ready", hint: null };
    return { status: "login_required", hint: `Run \`claude\` on ${cliEnvironment()} and complete /login, then retry.` };
  }

  private async readAuth(command: string) {
    const result = await execCli(command, ["auth", "status", "--json"], this.env);
    try {
      const auth: { loggedIn?: boolean; authMethod?: string; email?: string; orgName?: string; subscriptionType?: string } = JSON.parse(result.stdout);
      if (typeof auth?.loggedIn === "boolean") return auth;
    } catch {
      // CLI diagnostics can use plain text.
    }
  }

  /** `/usage` runs in the CLI itself (no model turn, no tokens) and prints the subscription's limits when signed in with one. */
  async planUsage() {
    const result = await execCli(this.command, ["-p", "/usage", "--output-format", "json", "--no-session-persistence"], this.env, 30_000, ensureWorkspaceDir());
    try { return parseClaudeUsage((JSON.parse(result.stdout) as { result?: unknown }).result); } catch { return null; }
  }

  override async accountInfo(): Promise<ProviderAccountInfo | undefined> {
    const auth = await this.readAuth(this.command);
    if (!auth?.loggedIn && !this.env.ANTHROPIC_API_KEY) return auth ? { state: "signed_out" } : undefined;
    const method = {
      api_key: "API key",
      api_key_helper: "API key helper",
      oauth_token: "OAuth token",
      third_party: "External credentials",
    }[auth?.authMethod ?? ""];
    return {
      state: "signed_in",
      details: [auth?.email, auth?.orgName, auth?.subscriptionType, method ?? (this.env.ANTHROPIC_API_KEY ? "API key" : undefined)]
        .filter((value): value is string => typeof value === "string" && value.length > 0),
      canLogout: Boolean(auth?.loggedIn && (!method || auth.email)),
    };
  }

  /**
   * Claude 5 models answer with empty thinking unless the request asks for summaries. The CLI's own flag for that is
   * hidden (not in `--help`) and missing from older versions, so a CLI that rejects it is opened again without it
   * and remembered: everything else works, there is just no thinking text to show.
   */
  private thinkingDisplay = true;
  /** `--replay-user-messages` is missing from the oldest CLIs; without it a message cannot be handed over during a turn. */
  private replayMessages = true;

  override async startSession(ctx: StartSessionContext): Promise<string> {
    for (;;) {
      try { return await this.openSession(ctx, this.thinkingDisplay, this.replayMessages); }
      catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        if (this.thinkingDisplay && /--thinking-display|thinking-display/.test(message)) {
          this.runtime.logger.warn("claude does not support --thinking-display; thinking will not be shown");
          this.thinkingDisplay = false;
        } else if (this.replayMessages && /replay-user-messages/.test(message)) {
          this.runtime.logger.warn("claude does not support --replay-user-messages; messages sent during a turn will be queued by the bridge");
          this.replayMessages = false;
        } else throw error;
      }
    }
  }

  private async openSession(ctx: StartSessionContext, thinkingDisplay: boolean, replayMessages: boolean): Promise<string> {
    if (ctx.resumeSessionId && !validNativeId(ctx.resumeSessionId)) throw new Error("Invalid Claude resume session ID");
    ctx.signal.throwIfAborted();
    const providerSessionId = `claude-${randomUUID()}`;
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), "excel-ai-claude-"));
    const mcpConfigPath = path.join(dir, "mcp.json");
    let transport: ClaudeProcess | undefined;
    try {
      fs.writeFileSync(mcpConfigPath, JSON.stringify({ mcpServers: {
        [MCP_SERVER_NAME]: { command: ctx.mcp.command, args: ctx.mcp.args, env: ctx.mcp.env },
      } }), { mode: 0o600 });
      const conversationId = ctx.resumeSessionId ?? randomUUID();
      const model = ctx.model ?? this.env.CLAUDE_MODEL;
      const systemPrompt = ctx.systemPrompt ?? SYSTEM_PROMPT;
      const systemPromptFile = systemPrompt.trim() ? path.join(dir, "system-prompt.txt") : undefined;
      // Official Office clients can supply prompts larger than Windows' command
      // line limit. Keep their exact instructions out of argv on every platform.
      if (systemPromptFile) fs.writeFileSync(systemPromptFile, systemPrompt, { encoding: "utf8", mode: 0o600 });
      const webTools = ctx.mcp.env.EXCEL_WEB_SEARCH === "1" ? ["WebSearch", "WebFetch"] : [];
      let session: ClaudeSession | undefined;
      transport = new ClaudeProcess({
        command: this.command,
        args: [
          "-p", "--input-format", "stream-json", "--permission-prompt-tool", "stdio",
          "--output-format", "stream-json", "--verbose", "--include-partial-messages",
          ...(replayMessages ? ["--replay-user-messages"] : []),
          ...(ctx.resumeSessionId ? ["--resume", conversationId] : ["--session-id", conversationId]),
          "--mcp-config", mcpConfigPath, "--strict-mcp-config",
          // Rebuild current prompt/tool schemas on resume instead of restoring
          // the CLI snapshot. Native conversation messages remain intact.
          "--system-prompt-snapshot", "off",
          "--tools", [...(ctx.mcp.toolNames ? [] : ["AskUserQuestion"]), ...webTools].join(","),
          "--allowedTools", `mcp__${MCP_SERVER_NAME}`, ...webTools,
          "--permission-mode", "default",
          // The add-in's instructions go after Claude Code's own prompt, which keeps its tool guidance. An API client that supplies the
          // whole prompt (the gateway) replaces it instead.
          ...(systemPromptFile ? [ctx.systemPromptMode === "replace" ? "--system-prompt-file" : "--append-system-prompt-file", systemPromptFile] : []),
          // Preserve the existing restriction to the empty scratch workspace.
          "--setting-sources", "project",
          ...(model ? ["--model", model] : []), "--effort", ctx.effort ?? "medium",
          ...(thinkingDisplay ? ["--thinking-display", "summarized"] : []),
        ],
        cwd: ensureWorkspaceDir(),
        // The effort is the `--effort` flag's, which the CLI can change while it runs; the environment variable would pin it
        // (and would also override the flag), so the CLI is started without one.
        env: withoutEffortLevel(this.env),
        onStderr: line => this.runtime.logger.debug(`claude stderr: ${line}`),
        onMessage: message => { if (session) this.onMessage(session, message); },
        onRuntimeClosed: ctx.onRuntimeClosed,
        onExit: error => {
          const active = session?.active;
          if (!active) return;
          if (!active.input.signal.aborted) active.queue.push({ type: "error", requestId: active.input.requestId,
            code: "provider_error", message: error.message });
          this.finish(session!, active.input.signal.aborted ? "cancelled" : "error");
        },
      });
      session = { requestUserInput: ctx.requestUserInput, mcp: ctx.mcp, mcpConfigPath,
        conversationId, resumable: Boolean(ctx.resumeSessionId), process: transport, active: null, replaysMessages: replayMessages, model: model ?? null, effort: ctx.effort ?? "medium" };
      await transport.request("initialize", ctx.signal);
      ctx.signal.throwIfAborted();
      this.sessions.set(providerSessionId, session);
      return providerSessionId;
    } catch (error) {
      await transport?.close();
      fs.rmSync(dir, { recursive: true, force: true });
      throw error;
    }
  }

  override async *sendTurn(input: SendTurnInput): AsyncIterable<ProviderEvent> {
    const session = this.sessions.get(input.providerSessionId);
    const { requestId } = input;
    if (!session || !session.process.alive) throw new Error("Claude session is not running; reconnect to resume the conversation");
    if (session.active) throw new Error("Another Claude turn is already running");
    if (input.signal.aborted) { yield { type: "turn_finished", requestId, reason: "cancelled" }; return; }
    if (session.resumable) yield { type: "session_info", requestId, provider: this.id,
      providerSessionId: session.conversationId, title: await this.sessionTitle(session.conversationId) };
    yield { type: "turn_started", requestId };

    if (input.command?.name === "skills") {
      const commands = await this.listCommands();
      const args = input.command.args;
      if (!args || args === "list") {
        yield { type: "message_completed", requestId, text: "Available Claude commands and skills:\n\n" + commands.filter(command => command.name !== "skills")
          .map(command => `- **/${command.name}** — ${command.description}`).join("\n") + "\n\nRun a skill with `/<name> <request>`." };
        yield { type: "turn_finished", requestId, reason: "completed" };
        return;
      }
      const [, name, task] = /^(\S+)(?:\s+([\s\S]*))?$/.exec(args)!;
      const target = commands.find(command => command.name === name && command.name !== "skills" && command.execution === "native");
      if (!target) throw new Error(`Unknown Claude skill or command: ${name}`);
      input = { ...input, command: { name: target.name, args: task ?? "" } };
    }
    const active: ClaudeTurn = { input, queue: new AsyncQueue(), translator: new ClaudeStreamTranslator(requestId),
      questions: new Map(), interruptSent: false, interruptController: new AbortController(), steered: new Set() };
    session.active = active;
    const abort = () => { void this.interrupt(session); };
    input.signal.addEventListener("abort", abort, { once: true });
    try {
      input.signal.throwIfAborted();
      await this.applyModel(session, input.model ?? this.env.CLAUDE_MODEL ?? null);
      await this.applyEffort(session, input.effort ?? "medium");
      const text = input.command ? `/${input.command.name}${input.command.args ? ` ${input.command.args}` : ""}` : buildTurnPrompt(input.prompt, input.selection);
      const content = input.images?.length ? [{ type: "text", text }, ...input.images.map(image => ({ type: "image", source: { type: "base64", media_type: image.mediaType, data: image.data } }))] : text;
      session.process.write({ type: "user", session_id: session.conversationId, parent_tool_use_id: null,
        message: { role: "user", content } });
      for await (const event of active.queue) {
        // Read the native title at completion, outside the stdout callback.
        if (event.type === "session_info") yield { ...event, title: await this.sessionTitle(event.providerSessionId) };
        else yield event;
      }
    } finally {
      active.interruptController.abort();
      input.signal.removeEventListener("abort", abort);
      for (const question of active.questions.values()) question.abort();
      if (session.active === active) {
        // An abandoned consumer must not leave a live turn feeding a future one.
        await session.process.close();
        session.active = null;
      }
    }
  }

  /** Switch the running CLI to another model (no model: its default) instead of opening it again. */
  private async applyModel(session: ClaudeSession, model: string | null): Promise<void> {
    if (model === session.model) return;
    try { await session.process.request("set_model", session.active?.interruptController.signal, 10_000, model ? { model } : {}); }
    catch (error) { throw new Error(`Could not change the model: ${error instanceof Error ? error.message : String(error)}`); }
    session.model = model;
  }

  /** Change the reasoning effort of the running CLI the way its own `/effort` does, instead of opening it again. */
  private async applyEffort(session: ClaudeSession, effort: string): Promise<void> {
    if (effort === session.effort) return;
    try { await session.process.request("apply_flag_settings", session.active?.interruptController.signal, 10_000, { settings: { effortLevel: effort } }); }
    catch (error) { throw new Error(`Could not change the effort: ${error instanceof Error ? error.message : String(error)}`); }
    session.effort = effort;
  }

  private onMessage(session: ClaudeSession, message: Record<string, any>): void {
    const active = session.active;
    if (!active) return; // Late notifications belong to the completed turn.
    const { requestId } = active.input;
    if (message.type === "control_cancel_request") {
      active.questions.get(message.request_id)?.abort();
      return;
    }
    if (message.type === "control_request") {
      void this.answerControl(session, active, message);
      return;
    }
    if (message.type === "user" && message.isReplay === true && typeof message.uuid === "string" && active.steered.delete(message.uuid) && active.steered.size === 0) {
      clearTimeout(active.steerTimer); // The CLI took it: it will answer inside the turn that is running, or a follow-up turn that ends this one.
      active.steerTimer = undefined;
    }
    const confirmsSession = (message.type === "result" || (message.type === "system" && message.subtype === "init"))
      && typeof message.session_id === "string" && validNativeId(message.session_id);
    if (confirmsSession) {
      if (session.resumable && session.conversationId !== message.session_id) {
        active.queue.push({ type: "error", requestId, code: "provider_error", message: "Claude returned a different session while resuming" });
        this.finish(session, "error");
        void session.process.close();
        return;
      }
      session.conversationId = message.session_id;
      session.resumable = true;
    }
    if (confirmsSession || (message.type === "result" && session.resumable)) active.queue.push({ type: "session_info", requestId,
      provider: this.id, providerSessionId: session.conversationId });
    for (const event of active.translator.translate(message)) {
      // The CLI reports an interrupted turn as an error result; the person asked for it, so it is not an error to show.
      if (event.type === "error" && (active.interruptSent || active.input.signal.aborted)) continue;
      if (event.type === "turn_finished") {
        if (this.holdForSteered(session, active, message)) continue;
        this.finish(session, active.input.signal.aborted ? "cancelled" : event.reason);
      }
      else active.queue.push(event.type === "usage_update" ? { ...event,
        usage: { ...event.usage, source: "claude_result", providerSessionId: session.conversationId } } : event);
    }
  }

  private async answerControl(session: ClaudeSession, active: ClaudeTurn, message: Record<string, any>): Promise<void> {
    const controller = new AbortController();
    active.questions.set(message.request_id, controller);
    let response: unknown = { behavior: "deny", message: "This tool is unavailable in the add-in." };
    try {
      if (message.request?.subtype === "can_use_tool" && message.request.tool_name === "AskUserQuestion") {
        response = await answerClaudeQuestion(message.request.input, session.requestUserInput, controller.signal);
      }
      if (session.active === active && !controller.signal.aborted && !active.input.signal.aborted) {
        session.process.write({ type: "control_response", response: { subtype: "success", request_id: message.request_id, response } });
      }
    } catch (error) {
      this.runtime.logger.warn("Claude permission response failed", { error: String(error) });
      if (session.active === active) await session.process.close();
    } finally { active.questions.delete(message.request_id); }
  }

  /** A result arrived while a message the person sent is still queued: the CLI runs it next, so the turn goes on. */
  private holdForSteered(session: ClaudeSession, active: ClaudeTurn, message: Record<string, any>): boolean {
    if (message.type !== "result" || message.is_error || active.steered.size === 0 || active.input.signal.aborted) return false;
    active.steerTimer ??= setTimeout(() => { if (session.active === active) this.finish(session, "completed"); }, STEER_PICKUP_MS);
    return true;
  }

  /** The CLI takes a message written to its input during a turn at its next step, so it is simply written. */
  async steerTurn(providerSessionId: string, text: string): Promise<boolean> {
    const session = this.sessions.get(providerSessionId);
    const active = session?.active;
    if (!session?.replaysMessages || !active || active.interruptSent || active.input.signal.aborted) return false;
    const uuid = randomUUID();
    active.steered.add(uuid);
    try {
      session.process.write({ type: "user", uuid, session_id: session.conversationId, parent_tool_use_id: null, message: { role: "user", content: text } });
    } catch {
      active.steered.delete(uuid);
      return false;
    }
    return true;
  }

  private finish(session: ClaudeSession, reason: "completed" | "cancelled" | "error"): void {
    const active = session.active;
    if (!active) return;
    clearTimeout(active.steerTimer);
    session.active = null;
    active.interruptController.abort();
    for (const question of active.questions.values()) question.abort();
    active.queue.push({ type: "turn_finished", requestId: active.input.requestId, reason });
    active.queue.end();
  }

  private async interrupt(session: ClaudeSession): Promise<void> {
    const active = session.active;
    if (!active || active.interruptSent) return;
    active.interruptSent = true;
    for (const question of active.questions.values()) question.abort();
    try { await session.process.request("interrupt", active.interruptController.signal, 5000); }
    catch {
      // Completion may race an interrupt ACK. Its timeout must never close a
      // process that has already moved on to another turn.
      if (session.active === active) await session.process.close();
    }
  }

  override async cancelTurn(providerSessionId: string): Promise<void> {
    const session = this.sessions.get(providerSessionId);
    if (session) await this.interrupt(session);
  }

  override async closeSession(providerSessionId: string): Promise<void> {
    const session = this.sessions.get(providerSessionId);
    this.sessions.delete(providerSessionId);
    if (!session) return;
    try { await session.process.close(); }
    finally { fs.rmSync(path.dirname(session.mcpConfigPath), { recursive: true, force: true }); }
  }

  override async dispose(): Promise<void> {
    await Promise.all([...this.sessions.keys()].map(id => this.closeSession(id)));
  }
}

/**
 * Turns Claude Code `stream-json` records into normalised provider events.
 * Pure (no I/O) so it is unit-testable against recorded streams.
 */
export class ClaudeStreamTranslator {
  /** Message ids whose text already streamed as deltas. */
  private readonly streamed = new Set<string>();
  /** Message ids whose thinking already streamed as deltas. */
  private readonly streamedThinking = new Set<string>();
  /** A thinking block was shown this turn: the next one starts a new paragraph. */
  private hadThinking = false;
  private thinkingBreak = false;
  private currentMessageId: string | null = null;
  private readonly toolNames = new Map<string, string>();

  constructor(private readonly requestId: string) {}

  translate(message: Record<string, any>): ProviderEvent[] {
    const { requestId } = this;
    // Sub-agent traffic is not shown to the user.
    if (message.parent_tool_use_id) return [];

    switch (message.type) {
      case "stream_event": {
        const event = message.event ?? {};
        if (event.type === "message_start") {
          this.currentMessageId = event.message?.id ?? null;
        } else if (event.type === "content_block_delta" && event.delta?.type === "text_delta" && event.delta.text) {
          if (this.currentMessageId) this.streamed.add(this.currentMessageId);
          return [{ type: "message_delta", requestId, text: String(event.delta.text) }];
        } else if (event.type === "content_block_start" && event.content_block?.type === "thinking") {
          this.thinkingBreak = this.hadThinking;
        } else if (event.type === "content_block_delta" && event.delta?.type === "thinking_delta" && event.delta.thinking) {
          if (this.currentMessageId) this.streamedThinking.add(this.currentMessageId);
          return [this.thinking(String(event.delta.thinking))];
        }
        return [];
      }

      case "assistant": {
        const out: ProviderEvent[] = [];
        const id: string | undefined = message.message?.id;
        for (const block of message.message?.content ?? []) {
          if (block.type === "thinking" && block.thinking) {
            // Without partial messages the whole block arrives here instead.
            if (!(id && this.streamedThinking.has(id))) {
              this.thinkingBreak = this.hadThinking;
              out.push(this.thinking(String(block.thinking)));
            }
          } else if (block.type === "text" && block.text) {
            if (!(id && this.streamed.has(id))) {
              out.push({ type: "message_delta", requestId, text: String(block.text) });
            }
            out.push({ type: "message_completed", requestId, text: String(block.text) });
          } else if (block.type === "tool_use") {
            const tool = stripPrefix(String(block.name));
            this.toolNames.set(String(block.id), tool);
            out.push({ type: "tool_started", requestId, callId: String(block.id), tool, args: block.input ?? {} });
          }
        }
        return out;
      }

      case "user": {
        const out: ProviderEvent[] = [];
        const content = message.message?.content;
        if (!Array.isArray(content)) return out;
        for (const block of content) {
          if (block.type !== "tool_result") continue;
          const callId = String(block.tool_use_id);
          const failed = block.is_error === true;
          out.push({
            type: "tool_finished",
            requestId,
            callId,
            tool: this.toolNames.get(callId) ?? "unknown",
            ok: !failed,
            error: failed ? toolResultText(block.content).slice(0, 500) || "tool call failed" : null,
          });
        }
        return out;
      }

      case "result": {
        const usage = message.usage;
        const events: ProviderEvent[] = [];
        if (usage && Number.isSafeInteger(usage.input_tokens) && Number.isSafeInteger(usage.output_tokens)) {
          const cachedInputTokens = Math.max(0, usage.cache_read_input_tokens ?? 0);
          const inputTokens = Math.max(0, usage.input_tokens) + cachedInputTokens + Math.max(0, usage.cache_creation_input_tokens ?? 0);
          const outputTokens = Math.max(0, usage.output_tokens);
          events.push({ type: "usage_update", requestId, usage: { inputTokens, outputTokens, cachedInputTokens,
            cacheWriteTokens: Math.max(0, usage.cache_creation_input_tokens ?? 0),
            uncachedInputTokens: Math.max(0, usage.input_tokens), totalTokens: inputTokens + outputTokens } });
        }
        if (message.is_error) {
          const text = String(message.result ?? "claude reported an error");
          const auth = message.api_error_status === 401 || message.api_error_status === 403;
          return [
            ...events,
            { type: "error", requestId, code: auth ? "login_required" : "provider_error", message: text },
            { type: "turn_finished", requestId, reason: "error" },
          ];
        }
        return [...events, { type: "turn_finished", requestId, reason: "completed" }];
      }

      default:
        return [];
    }
  }

  private thinking(text: string): ProviderEvent {
    const prefix = this.thinkingBreak ? "\n\n" : "";
    this.thinkingBreak = false;
    this.hadThinking = true;
    return { type: "thinking_delta", requestId: this.requestId, text: prefix + text };
  }
}

function stripPrefix(name: string): string {
  return name.startsWith(MCP_PREFIX) ? name.slice(MCP_PREFIX.length) : name;
}

function toolResultText(content: unknown): string {
  if (typeof content === "string") return content;
  if (Array.isArray(content)) {
    return content.map((c) => (typeof c === "string" ? c : (c as { text?: string }).text ?? "")).join(" ");
  }
  return "";
}
