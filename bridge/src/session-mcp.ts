import { encodePaneTools, type ProviderCapabilities } from "../../protocol/src/index.js";
import type { McpEndpoint } from "../../providers/src/types.js";
import type { BridgeConfig } from "./config.js";
import { officeToolCatalog } from "../../shared/src/catalog.js";
import { discoverMcpCatalog } from "../../shared/src/mcp-catalog.js";
import type { McpServers } from "../../shared/src/mcp-servers.js";
import type { WorkbookSession } from "./session.js";

/**
 * Discover the tools of the external MCP servers a pane has enabled and remember them on the session. The Office
 * catalog is passed along so a server cannot shadow a built-in tool name.
 */
export async function discoverSessionMcp(mcpServers: McpServers, allowOfficeJs: boolean, session: WorkbookSession) {
  const enabled = JSON.stringify([...session.enabledMcpServers].sort());
  const catalog = await discoverMcpCatalog(mcpServers, session.id, session.enabledMcpServers,
    new Set(officeToolCatalog(session.host, allowOfficeJs, session.toolGroups()).map(tool => tool.name)), session.turnController?.signal);
  if (enabled !== JSON.stringify([...session.enabledMcpServers].sort())) throw new Error("MCP selection changed during discovery; retry the request");
  session.externalMcpTools = catalog;
  return catalog;
}

/** Provider MCP transport and native tool names for this pane. */
export function sessionMcpEndpoint(config: BridgeConfig, session: WorkbookSession, capabilities: ProviderCapabilities): McpEndpoint {
  return {
    bridgeUrl: config.publicBaseUrl,
    sessionId: session.id,
    token: session.sessionToken,
    ...(capabilities.explicitToolNames ? { toolNames: [...officeToolCatalog(session.host, config.allowOfficeJs, session.toolGroups()).map(tool => tool.name), ...session.externalMcpTools.keys()] } : {}),
    command: config.mcp.command,
    args: config.mcp.args,
    env: {
      EXCEL_BRIDGE_URL: config.publicBaseUrl,
      EXCEL_SESSION_ID: session.id,
      EXCEL_SESSION_TOKEN: session.sessionToken,
      OFFICE_HOST: session.host,
      ...(session.paneTools ? { EXCEL_PANE_TOOLS: encodePaneTools(session.paneTools) } : {}),
      ...(session.toolGroups().runtime ? { EXCEL_RUNTIME: session.toolGroups().runtime! } : {}),
      ...(session.enabledMcpServers.size ? { EXCEL_DYNAMIC_TOOLS: "1" } : {}),
      ...(session.capabilities.webSearch ? { EXCEL_WEB_SEARCH: "1" } : {}),
      ...(session.capabilities.playwright ? { EXCEL_PLAYWRIGHT: "1" } : {}),
      ...(session.capabilities.connectedFiles ? { EXCEL_CONNECTED_FILES: "1" } : {}),
      ...(session.capabilities.lazySchemas ? { EXCEL_TOOL_SCHEMAS: "lazy" } : {}),
      ...(config.allowOfficeJs ? { EXCEL_ALLOW_OFFICE_JS: "1" } : {}),
      ...(config.tls ? { NODE_EXTRA_CA_CERTS: config.tls.certPath } : {}),
    },
  };
}
