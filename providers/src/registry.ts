import type { ProviderAdapter, ProviderModelCatalog, ProviderRuntime } from "./types.js";
import type { PlanUsage } from "../../protocol/src/usage.js";
import { PROVIDER_IDS, type ProviderId } from "../../protocol/src/index.js";
import { ClaudeAdapter } from "./claude/adapter.js";
import { CopilotAdapter } from "./copilot/adapter.js";
import { CodexAdapter } from "./codex/adapter.js";
import { OpencodeAdapter } from "./opencode/adapter.js";
import { AntigravityAdapter } from "./antigravity/adapter.js";
import { ProfiledAdapter, type AdapterClass } from "./profiled.js";
import type { TerminalAgentSpec } from "./terminal-agent.js";

const MODEL_CACHE_TTL_MS = 5 * 60_000;

export class ProviderRegistry {
  private readonly adapters = new Map<ProviderId, ProviderAdapter>();
  private readonly modelCatalogs = new Map<ProviderId, { at: number; value: ProviderModelCatalog; revision?: string }>();
  private readonly planUsages = new Map<ProviderId, { at: number; promise: Promise<PlanUsage | null> }>();
  private readonly modelLoading = new Map<ProviderId, { revision?: string; adapter: ProviderAdapter; promise: Promise<ProviderModelCatalog> }>();

  register(adapter: ProviderAdapter): this {
    this.adapters.set(adapter.id, adapter);
    this.invalidateModels(adapter.id);
    return this;
  }

  get(id: ProviderId): ProviderAdapter | undefined {
    return this.adapters.get(id);
  }

  require(id: ProviderId): ProviderAdapter {
    const adapter = this.get(id);
    if (!adapter) throw new Error(`no adapter registered for provider '${id}'`);
    return adapter;
  }

  ids(): ProviderId[] {
    return [...this.adapters.keys()];
  }

  cachedModels(id: ProviderId): ProviderModelCatalog | null {
    const adapter = this.require(id), revision = adapter.runtimeRevision?.();
    const cached = this.modelCatalogs.get(id);
    return cached && cached.revision === revision && Date.now() - cached.at < MODEL_CACHE_TTL_MS ? cached.value : null;
  }

  async listModels(id: ProviderId): Promise<ProviderModelCatalog> {
    const cached = this.cachedModels(id);
    if (cached) return cached;
    const adapter = this.require(id), revision = adapter.runtimeRevision?.();
    const pending = this.modelLoading.get(id);
    if (pending && pending.revision === revision && pending.adapter === adapter) return pending.promise;
    const loading = { revision, adapter, promise: undefined as unknown as Promise<ProviderModelCatalog> };
    loading.promise = Promise.resolve().then(() => adapter.listModels?.() ?? { models: [], defaultModelId: null }).then(value => {
      if (this.modelLoading.get(id) === loading && this.get(id) === adapter && adapter.runtimeRevision?.() === revision) this.modelCatalogs.set(id, { at: Date.now(), value, revision });
      return value;
    }).finally(() => { if (this.modelLoading.get(id) === loading) this.modelLoading.delete(id); });
    this.modelLoading.set(id, loading);
    return loading.promise;
  }

  /** How much of the account's plan limits the provider's CLI says is used. One CLI run per minute at most; a failed run is not kept. */
  planUsage(id: ProviderId): Promise<PlanUsage | null> {
    const adapter = this.require(id), cached = this.planUsages.get(id);
    if (cached && Date.now() - cached.at < 60_000) return cached.promise;
    const promise = Promise.resolve().then(() => adapter.planUsage?.() ?? null);
    this.planUsages.set(id, { at: Date.now(), promise });
    promise.catch(() => { if (this.planUsages.get(id)?.promise === promise) this.planUsages.delete(id); });
    return promise;
  }

  invalidateModels(id: ProviderId): void {
    this.modelCatalogs.delete(id);
    this.modelLoading.delete(id);
  }

  async detectAll() {
    return Promise.all([...this.adapters.values()].map((adapter) => adapter.detect()));
  }

  async disposeAll(): Promise<void> {
    await Promise.all([...this.adapters.values()].map((adapter) => adapter.dispose()));
    this.adapters.clear();
    this.modelCatalogs.clear(); this.modelLoading.clear(); this.planUsages.clear();
  }
}

/** Exhaustive against the shared protocol catalog: adding an ID requires an adapter. */
const adapters: Record<ProviderId, AdapterClass> = {
  claude: ClaudeAdapter,
  copilot: CopilotAdapter,
  codex: CodexAdapter,
  opencode: OpencodeAdapter,
  antigravity: AntigravityAdapter,
};

/** The providers whose terminal CLI can be given an MCP server, with how each is asked to. */
export function terminalAgents(): Array<{ id: ProviderId; spec: TerminalAgentSpec }> {
  return PROVIDER_IDS.flatMap((id) => adapters[id].terminal ? [{ id, spec: adapters[id].terminal! }] : []);
}

/** One adapter that uses the given environment as it is, with no runtime profile in between (checks run by the installer). */
export function createAdapter(id: ProviderId, runtime: ProviderRuntime): ProviderAdapter {
  return new adapters[id](runtime);
}

export function createDefaultRegistry(runtime: ProviderRuntime): ProviderRegistry {
  const registry = new ProviderRegistry();
  for (const id of PROVIDER_IDS) registry.register(new ProfiledAdapter(id, runtime, adapters[id]));
  return registry;
}
