import http from "node:http";
import https from "node:https";
import fs from "node:fs";
import path from "node:path";
import { randomBytes, randomUUID, createHash, timingSafeEqual } from "node:crypto";
import { fileURLToPath } from "node:url";
import type { ProviderId } from "../../protocol/src/index.js";
import { createDefaultRegistry, type ProviderRegistry } from "../../providers/src/registry.js";
import type { ProviderModelCatalog } from "../../providers/src/types.js";
import { refuseForeignPeers, type PeerCheck } from "../../shared/src/peer-identity.js";
import { GatewayEngine } from "./engine.js";
import { ConversationStore } from "./conversations.js";
import { ApiError, parseRequest, stable, type ApiMessage, type MessagesRequest } from "./protocol.js";
import { publicModelId, routeModel, type GatewayConfig, type Route } from "./config.js";

function matches(value: string | undefined, secret: string) {
  if (!value) return false;
  const a = Buffer.from(value), b = Buffer.from(secret);
  return a.length === b.length && timingSafeEqual(a, b);
}
/** How long one provider CLI may take to list its models before the list is sent without it. */
export const MODEL_LIST_BUDGET_MS = 4_000;
const MODEL_CATALOG_TTL_MS = 300_000;
export interface ServerOptions {
  modelBudgetMs?: number;
  config: GatewayConfig; token: string; tls: { cert: string; key: string } | null;
  registry?: ProviderRegistry; relayEntry?: string; log?: (entry: object) => void;
  onShutdown?: () => void;
  conversationFile?: string;
  /** Replaces the same-Windows-user check on each connection (tests). */
  peerCheck?: PeerCheck;
}
export class GatewayServer {
  private readonly servers: Array<http.Server | https.Server> = [];
  private readonly relayToken = randomBytes(32).toString("hex");
  private readonly registry: ProviderRegistry;
  private engine!: GatewayEngine;
  private url = "";
  private stopping = false;
  private ready = false;
  private maintenance = false;
  private readonly probing = new Map<string, Promise<ApiMessage>>();
  private catalog?: { value: ReturnType<GatewayServer["buildCatalog"]>; expires: number };
  private catalogLoading?: Promise<ReturnType<GatewayServer["buildCatalog"]>>;
  private catalogTimer?: NodeJS.Timeout;
  private readonly providerModels = new Map<ProviderId, ProviderModelCatalog>();
  private readonly providerLoads = new Map<ProviderId, Promise<ProviderModelCatalog | null>>();
  constructor(readonly options: ServerOptions) {
    if (!options.token || options.token.length < 16) throw new Error("Gateway token must contain at least 16 characters");
    this.registry = options.registry ?? createDefaultRegistry({ bridgeUrl: "", mcp: { command: "", args: [] },
      logger: { debug() {}, warn: message => options.log?.({ event: "provider_warning", message }) } });
  }
  async listen() {
    const handler = (req: http.IncomingMessage, res: http.ServerResponse) => {
      void this.handle(req, res).catch(error => this.error(res, error));
    };
    try {
      for (const host of this.options.tls ? ["127.0.0.1", "::1"] : ["127.0.0.1"]) {
        const server = this.options.tls ? https.createServer({ cert: fs.readFileSync(this.options.tls.cert), key: fs.readFileSync(this.options.tls.key) }, handler) : http.createServer(handler);
        server.headersTimeout = 30_000;
        server.requestTimeout = 60_000;
        // Loopback is shared by every user on the machine; the token alone must not be the only fence.
        refuseForeignPeers(server, peer => this.options.log?.({ event: "foreign_peer_refused", ...peer }), this.options.peerCheck);
        try {
          await new Promise<void>((resolve, reject) => { server.once("error", reject); server.listen(this.options.config.port, host, resolve); });
        } catch (error) {
          // IPv6 loopback is optional; IPv4 is the URL the relay and clients use.
          if (host === "::1" && ["EADDRNOTAVAIL", "EAFNOSUPPORT"].includes((error as NodeJS.ErrnoException).code ?? "")) continue;
          this.servers.push(server);
          throw error;
        }
        this.servers.push(server);
        const port = (server.address() as { port: number }).port;
        this.url = `${this.options.tls ? "https" : "http"}://127.0.0.1:${port}`;
      }
      const sibling = fileURLToPath(new URL("./relay.js", import.meta.url));
      const entry = this.options.relayEntry ?? (fs.existsSync(sibling) ? sibling : fileURLToPath(new URL("../../dist/gateway/src/relay.js", import.meta.url)));
      if (!fs.existsSync(entry)) throw new Error("Gateway relay is missing. Build the server before starting it.");
      this.engine = new GatewayEngine(this.options.config, this.registry, { url: this.url, token: this.relayToken, entry, ca: this.options.tls?.cert }, this.options.log, new ConversationStore(this.options.conversationFile));
      // The model list is filled in the background: a slow CLI must not keep the gateway from answering.
      void this.models().catch(() => {});
      this.catalogTimer = setInterval(() => { if (!this.stopping) void this.models().catch(() => {}); }, MODEL_CATALOG_TTL_MS);
      this.catalogTimer.unref();
      if (this.options.config.warmupOnStart) await this.warmup();
      this.ready = true;
      return this.url;
    } catch (error) { await this.close(); throw error; }
  }
  private json(res: http.ServerResponse, status: number, data: unknown) {
    res.writeHead(status, { "content-type": "application/json; charset=utf-8" }); res.end(JSON.stringify(data));
  }
  private error(res: http.ServerResponse, error: unknown) {
    if (res.destroyed || res.writableEnded) return;
    const e = error instanceof ApiError ? error : new ApiError(500, "api_error", "Gateway internal error");
    this.options.log?.({ event: "error", status: e.status, type: e.type,
      ...(e.status === 400 || e.status === 409 ? { detail: e.message } : {}) });
    const payload = { type: "error", request_id: res.getHeader("request-id"), error: { type: e.type, message: e.message } };
    if (res.headersSent) { res.write(`event: error\ndata: ${JSON.stringify(payload)}\n\n`); res.end(); }
    else this.json(res, e.status, payload);
  }
  private async body(req: http.IncomingMessage) {
    return new Promise<any>((resolve, reject) => {
      const chunks: Buffer[] = []; let bytes = 0; let failed = false;
      req.on("data", data => {
        if (failed) return; // Drain the socket so the HTTP 413 can reach the client.
        const chunk = Buffer.from(data); bytes += chunk.length;
        if (bytes > this.options.config.maxBodyBytes) {
          failed = true; chunks.length = 0;
          reject(new ApiError(413, "request_too_large", "Request body exceeds configured limit")); return;
        }
        chunks.push(chunk);
      });
      req.on("error", reject);
      req.on("aborted", () => reject(new ApiError(499, "api_error", "Client disconnected during upload")));
      req.on("end", () => {
        if (failed) return;
        try { resolve(JSON.parse(Buffer.concat(chunks).toString("utf8"))); }
        catch { reject(new ApiError(400, "invalid_request_error", "Expected a JSON request body")); }
      });
    });
  }
  private async handle(req: http.IncomingMessage, res: http.ServerResponse) {
    const route = new URL(req.url ?? "/", this.url || "http://localhost").pathname;
    const requestId = `req_agw_${randomUUID()}`;
    res.setHeader("request-id", requestId); res.setHeader("cache-control", "no-store");
    res.on("finish", () => this.options.log?.({ event: "request", method: req.method, path: route, status: res.statusCode, requestId }));
    if (this.stopping) throw new ApiError(503, "api_error", "Gateway shutting down");
    if (route.startsWith("/internal/")) {
      if (!matches(req.headers.authorization, `Bearer ${this.relayToken}`)) throw new ApiError(401, "authentication_error", "Invalid relay token");
      if (req.method !== "POST") throw new ApiError(405, "invalid_request_error", "Expected POST");
      const body = await this.body(req);
      if (typeof body?.session !== "string") throw new ApiError(400, "invalid_request_error", "Missing tool session");
      if (route === "/internal/tools") return this.json(res, 200, this.engine.tools(body.session));
      if (route === "/internal/tool" && typeof body.name === "string" && body.arguments && typeof body.arguments === "object" && !Array.isArray(body.arguments)) {
        return this.json(res, 200, await this.engine.invoke(body.session, body.name, body.arguments));
      }
      throw new ApiError(400, "invalid_request_error", "Invalid relay request");
    }
    const origin = req.headers.origin;
    res.setHeader("vary", "Origin, Access-Control-Request-Headers");
    if (origin && !this.options.config.allowedOrigins.includes(origin)) throw new ApiError(403, "permission_error", "Origin is not allowed");
    if (origin) res.setHeader("access-control-allow-origin", origin);
    res.setHeader("access-control-allow-methods", "GET, POST, OPTIONS");
    res.setHeader("access-control-allow-headers", req.headers["access-control-request-headers"] ?? "x-api-key, authorization, content-type, anthropic-version, anthropic-beta, anthropic-dangerous-direct-browser-access");
    res.setHeader("access-control-allow-private-network", "true");
    res.setHeader("access-control-expose-headers", "request-id, x-agent-gateway-provider, x-agent-gateway-model, x-agent-gateway-usage, x-agent-gateway-conflict");
    if (req.method === "OPTIONS") { res.writeHead(204); res.end(); return; }
    if (req.method === "GET" && ["/", "/health"].includes(route)) return this.json(res, 200, { status: "ok", service: "agent-gateway", mode: "cli", ready: this.ready, sessions: this.engine?.activeSessions ?? 0, busySessions: this.engine?.busySessions ?? 0, instance: process.env.AGENT_GATEWAY_INSTANCE ?? null });
    const valid = matches(typeof req.headers["x-api-key"] === "string" ? req.headers["x-api-key"] : undefined, this.options.token)
      || matches(req.headers.authorization, `Bearer ${this.options.token}`);
    if (!valid) throw new ApiError(401, "authentication_error", "Invalid gateway token");
    if (req.method === "POST" && route === "/gateway/maintenance") {
      const busy = this.engine.busySessions > 0 || this.probing.size > 0;
      if (busy) return this.json(res, 409, { busy: true });
      this.maintenance = true; return this.json(res, 200, { busy: false, maintenance: true });
    }
    if (req.method === "POST" && route === "/gateway/resume") { this.maintenance = false; return this.json(res, 200, { maintenance: false }); }
    if (this.maintenance && ["/v1/messages", "/v1/models", "/gateway/warmup"].includes(route)) throw new ApiError(503, "api_error", "Gateway is switching releases; retry after it restarts");
    if (req.method === "POST" && route === "/gateway/shutdown" && this.options.onShutdown) {
      if (this.engine.busySessions > 0 || this.probing.size > 0) return this.json(res, 409, { busy: true });
      this.maintenance = true;
      this.json(res, 200, { status: "stopping" });
      setImmediate(this.options.onShutdown); return;
    }
    if (req.method === "POST" && route === "/gateway/warmup") {
      if (!await this.warmup()) throw new ApiError(502, "api_error", "Provider warmup failed; inspect gateway.log");
      this.json(res, 200, { status: "ready" }); return;
    }
    if (req.method === "GET" && route === "/v1/models") return this.json(res, 200, await this.models());
    if (req.method === "GET" && route === "/gateway/status") return this.json(res, 200, { config: this.options.config, providers: await Promise.all(this.options.config.enabledProviders.map(id => this.registry.require(id).detect())), activeSessions: this.engine.activeSessions });
    if (req.method === "POST" && route === "/v1/messages/count_tokens") throw new ApiError(501, "api_error", "CLI transports do not expose an exact token-count API");
    if (req.method !== "POST" || route !== "/v1/messages") throw new ApiError(404, "not_found_error", "Unknown gateway endpoint");
    const request = parseRequest(await this.body(req));
    await this.engine.prepareRequest(request);
    // Upload/discovery can yield while maintenance is admitted. No await may
    // separate this final gate from registering the turn with the engine.
    if (this.maintenance || this.stopping) throw new ApiError(503, "api_error", "Gateway is switching releases; retry after it restarts");
    const isProbe = request.max_tokens === 1 && !request.stream && !request.system && !request.tools?.length
      && request.messages.length === 1 && request.messages[0]?.role === "user" && request.messages[0]?.content === "x";
    const target = routeModel(request.model, this.options.config, isProbe);
    target.effort = request.output_config?.effort === "max" ? "high" : request.output_config?.effort
      ?? (request.thinking?.type === "disabled" ? "low" : request.thinking?.type === "enabled"
        ? (request.thinking.budget_tokens ?? 8192) > 8192 ? "high" : "medium" : target.effort);
    res.setHeader("x-agent-gateway-provider", target.provider);
    res.setHeader("x-agent-gateway-model", target.model ?? "default");
    res.setHeader("x-agent-gateway-usage", "reported-at-cli-turn-completion");
    this.options.log?.({ event: "route", requestId, provider: target.provider, model: target.model, apiModel: request.model });
    // The official client checks each model with this exact one-token 'x' request and gives up after five seconds,
    // while a CLI turn takes longer than that. The check is answered at once, without running the CLI: the model is
    // accepted when it routes to an enabled provider, and a CLI that cannot answer shows its error on the first real message.
    if (isProbe) {
      res.setHeader("x-agent-gateway-check", "answered-without-cli");
      return this.json(res, 200, { id: `msg_agw_check_${randomUUID().replaceAll("-", "")}`, type: "message", role: "assistant", model: request.model,
        content: [{ type: "text", text: "" }], stop_reason: "end_turn", stop_sequence: null, usage: { input_tokens: 0, output_tokens: 0 } } satisfies ApiMessage);
    }
    const owner = createHash("sha256").update(this.options.token).digest("hex");
    let running;
    try { running = this.engine.open(request, target, owner); }
    catch (error) {
      // Official browser add-ins retry HTTP 409 silently and hide the reason; surface terminal conversation conflicts
      // as a clear assistant notice without starting a provider turn or altering conversation checkpoints.
      if (request.stream && origin && error instanceof ApiError && error.status === 409 && error.terminalConflict) {
        this.options.log?.({ event: "error", status: error.status, type: error.type, detail: error.message, surfacedAsMessage: true });
        res.setHeader("x-agent-gateway-conflict", "409");
        return this.streamNotice(res, request.model, `[Gateway] ${error.message}\n\nNo provider action was run to keep your document safe. Please start a new chat to continue.`);
      }
      throw error;
    }
    res.once("close", () => { if (!res.writableFinished) running.cancel(); });
    if (!request.stream) return this.json(res, 200, await running.segment.result);
    res.writeHead(200, { "content-type": "text/event-stream; charset=utf-8", "x-accel-buffering": "no" });
    const send = (type: string, data: object) => { if (!res.destroyed) res.write(`event: ${type}\ndata: ${JSON.stringify(data)}\n\n`); };
    send("message_start", { type: "message_start", message: { id: `msg_agw_${randomUUID().replaceAll("-", "")}`, type: "message", role: "assistant", model: request.model, content: [], stop_reason: null, stop_sequence: null, usage: { input_tokens: 0, output_tokens: 0 } } });
    let hasText = false;
    const unsubscribe = running.segment.onText(text => {
      if (!hasText) { hasText = true; send("content_block_start", { type: "content_block_start", index: 0, content_block: { type: "text", text: "" } }); }
      send("content_block_delta", { type: "content_block_delta", index: 0, delta: { type: "text_delta", text } });
    });
    const keepalive = setInterval(() => send("ping", { type: "ping" }), 10_000); keepalive.unref();
    try {
      const message = await running.segment.result;
      if (hasText) send("content_block_stop", { type: "content_block_stop", index: 0 });
      let index = hasText ? 1 : 0;
      for (const content of message.content.filter(b => b.type !== "text" || !hasText)) {
        const value = content.type === "tool_use" ? { ...content, input: {} } : content;
        send("content_block_start", { type: "content_block_start", index, content_block: value });
        if (content.type === "tool_use") send("content_block_delta", { type: "content_block_delta", index, delta: { type: "input_json_delta", partial_json: JSON.stringify(content.input) } });
        send("content_block_stop", { type: "content_block_stop", index }); index++;
      }
      send("message_delta", { type: "message_delta", delta: { stop_reason: message.stop_reason, stop_sequence: null }, usage: message.usage });
      send("message_stop", { type: "message_stop" }); res.end();
    } finally { unsubscribe(); clearInterval(keepalive); }
  }
  private streamNotice(res: http.ServerResponse, model: string, text: string) {
    res.writeHead(200, { "content-type": "text/event-stream; charset=utf-8", "x-accel-buffering": "no" });
    const send = (type: string, data: object) => { if (!res.destroyed) res.write(`event: ${type}\ndata: ${JSON.stringify(data)}\n\n`); };
    send("message_start", { type: "message_start", message: { id: `msg_agw_conflict_${randomUUID().replaceAll("-", "")}`, type: "message", role: "assistant", model, content: [], stop_reason: null, stop_sequence: null, usage: { input_tokens: 0, output_tokens: 0 } } });
    send("content_block_start", { type: "content_block_start", index: 0, content_block: { type: "text", text: "" } });
    send("content_block_delta", { type: "content_block_delta", index: 0, delta: { type: "text_delta", text } });
    send("content_block_stop", { type: "content_block_stop", index: 0 });
    send("message_delta", { type: "message_delta", delta: { stop_reason: "end_turn", stop_sequence: null }, usage: { input_tokens: 0, output_tokens: 0 } });
    send("message_stop", { type: "message_stop" });
    res.end();
  }
  private async models() {
    if (this.catalog && this.catalog.expires > Date.now()) return this.catalog.value;
    if (!this.catalogLoading) {
      this.catalogLoading = this.computeModels().then(() => {
        const value = this.buildCatalog();
        this.catalog = { value, expires: Date.now() + MODEL_CATALOG_TTL_MS };
        return value;
      }).finally(() => { this.catalogLoading = undefined; });
      void this.catalogLoading.catch(() => {});
    }
    // Native CLI discovery must not block the client's five-second login window.
    return this.catalog?.value ?? this.catalogLoading;
  }
  private loadProviderModels(provider: ProviderId): Promise<ProviderModelCatalog | null> {
    const existing = this.providerLoads.get(provider);
    if (existing) return existing;
    const load = (async () => {
      const detection = await this.registry.require(provider).detect();
      return detection.installed ? (await this.registry.listModels(provider).catch(error => {
        this.options.log?.({ event: "models_failed", provider, message: error instanceof Error ? error.message : String(error) });
        return null;
      })) ?? { models: [], defaultModelId: null } : null;
    })().finally(() => { if (this.providerLoads.get(provider) === load) this.providerLoads.delete(provider); });
    this.providerLoads.set(provider, load);
    return load;
  }
  private async computeModels() {
    const config = this.options.config;
    await Promise.all(config.enabledProviders.map(async provider => {
      const cached = this.registry.cachedModels(provider);
      if (cached) {
        this.providerModels.set(provider, cached);
        return;
      }
      const started = Date.now(), budget = this.options.modelBudgetMs ?? MODEL_LIST_BUDGET_MS;
      const load = this.loadProviderModels(provider);
      // One slow CLI gets a fixed time, then the list goes out without it; when it finishes in the background,
      // the catalog is rebuilt immediately so the next request has its models without waiting on detect() again.
      let timer: NodeJS.Timeout | undefined;
      const late = Symbol("late");
      const result = await Promise.race([load, new Promise<typeof late>(resolve => { timer = setTimeout(() => resolve(late), budget); })]).finally(() => clearTimeout(timer));
      if (result === late) {
        this.options.log?.({ event: "models_slow", provider, budgetMs: budget });
        void load.then(loaded => {
          if (this.stopping) return;
          this.options.log?.({ event: "models_listed", provider, ms: Date.now() - started, count: loaded?.models.length ?? 0 });
          if (loaded) this.providerModels.set(provider, loaded);
          else this.providerModels.delete(provider);
          if (this.catalog) this.catalog = { value: this.buildCatalog(), expires: Date.now() + MODEL_CATALOG_TTL_MS };
        }, () => {});
        return;
      }
      this.options.log?.({ event: "models_listed", provider, ms: Date.now() - started, count: result?.models.length ?? 0 });
      if (result) this.providerModels.set(provider, result);
      else this.providerModels.delete(provider);
    }));
  }
  private buildCatalog() {
    const names = new Map<string, string>();
    const config = this.options.config;
    for (const model of config.compatibilityModels) {
      const target = config.aliases[model] ?? config.defaultRoute;
      names.set(model, `${model} → ${target.provider}/${target.model ?? "default"}`);
    }
    for (const [alias, target] of Object.entries(config.aliases)) if (config.enabledProviders.includes(target.provider)) names.set(alias, `${alias} → ${target.provider}/${target.model ?? "default"}`);
    for (const provider of config.enabledProviders) {
      const result = this.providerModels.get(provider);
      if (!result) continue;
      names.set(`${provider}/default`, `${provider} · default CLI model`);
      for (const model of result.models) names.set(`${provider}/${model.id}`, `${provider} · ${model.name}`);
    }
    for (const [id, label] of [...names]) if (!/claude|sonnet|opus|haiku|anthropic/i.test(id)) names.set(`${id} [Claude API]`, `${label} · Claude API protocol`);
    const first = `${config.defaultRoute.provider}/default`;
    const rank = (id: string) => id === first ? 0 : id === `${first} [Claude API]` ? 1 : 2;
    const data = [...names].filter(([id]) => !(id.endsWith(" [Claude API]") && config.modelNames[id.slice(0, -" [Claude API]".length)]))
      .sort(([a], [b]) => rank(a) - rank(b) || a.localeCompare(b))
      .map(([id, display_name]) => ({ id: publicModelId(id, config), type: "model", display_name: config.modelNames[id] ?? display_name, created_at: "1970-01-01T00:00:00Z" }));
    return { data, has_more: false, first_id: data[0]?.id ?? null, last_id: data.at(-1)?.id ?? null };
  }
  /** Runs one real one-token turn per route (warm-up); concurrent runs for the same route share it. */
  private probe(target: Route, request: MessagesRequest, owner: string) {
    const key = stable(target);
    let pending = this.probing.get(key);
    if (!pending) {
      pending = this.engine.open(request, target, owner).segment.result.finally(() => this.probing.delete(key));
      this.probing.set(key, pending);
      void pending.catch(() => {});
    }
    return pending;
  }
  private async warmup() {
    const request = parseRequest({ model: `${this.options.config.defaultRoute.provider}/default`, max_tokens: 1, messages: [{ role: "user", content: "x" }] });
    const target = routeModel(request.model, this.options.config);
    try {
      const owner = createHash("sha256").update(this.options.token).digest("hex");
      await this.probe(target, request, owner);
      this.options.log?.({ event: "warmup_ready", provider: target.provider, model: target.model });
      return true;
    } catch (error) {
      this.options.log?.({ event: "warmup_failed", message: error instanceof Error ? error.message : String(error) });
      return false;
    }
  }
  async close() {
    if (this.stopping) return;
    this.stopping = true;
    if (this.catalogTimer) { clearInterval(this.catalogTimer); this.catalogTimer = undefined; }
    await this.engine?.close();
    await this.registry.disposeAll();
    await Promise.all(this.servers.map(server => new Promise<void>(resolve => { server.close(() => resolve()); server.closeAllConnections(); })));
  }
}
