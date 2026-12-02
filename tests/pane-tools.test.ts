import { describe, expect, it } from "vitest";
import { ClientInfoSchema, encodePaneTools, exposedToolNamesForHost, toolGroupsFromEnv } from "../protocol/src/index.js";
import { officeToolCatalog } from "../shared/src/catalog.js";
import { WorkbookSession } from "../bridge/src/session.js";

describe("tools a pane can execute", () => {
  const groups = { paneTools: ["read_range", "write_range"] };

  it("offers every tool of the host when the pane does not list any", () => {
    expect(exposedToolNamesForHost("excel", true, {})).toContain("format_range");
  });

  it("limits the tools the pane executes but never the ones the bridge answers itself", () => {
    const names = exposedToolNamesForHost("excel", true, groups);
    expect(names).toContain("read_range");
    expect(names).toContain("write_range");
    expect(names).not.toContain("format_range");
    expect(names).toContain("list_skills");
    expect(names).toContain("run_python");
  });

  it("shapes the catalog the model sees", () => {
    const offered = officeToolCatalog("excel", true, groups).map((tool) => tool.name);
    expect(offered).toContain("write_range");
    expect(offered).not.toContain("sort_range");
  });

  it("travels to the MCP process through the environment", () => {
    expect(toolGroupsFromEnv({ EXCEL_PANE_TOOLS: encodePaneTools(["read_range", "write_range"]) }).paneTools).toEqual(["read_range", "write_range"]);
    expect(toolGroupsFromEnv({}).paneTools).toBeUndefined();
    expect(toolGroupsFromEnv({ EXCEL_PANE_TOOLS: "not json" }).paneTools).toBeUndefined();
  });

  it("keeps a pane with no tools restricted, also in the MCP process", () => {
    const empty = toolGroupsFromEnv({ EXCEL_PANE_TOOLS: encodePaneTools([]) });
    expect(empty.paneTools).toEqual([]);
    const names = exposedToolNamesForHost("excel", true, empty);
    expect(names).not.toContain("read_range");
    expect(names).toContain("list_skills");
  });

  it("is stored on the session without unknown names", () => {
    const wps = new WorkbookSession("connection-wps-1", { host: "excel", runtime: "wps", tools: ["read_range", "not_a_tool"] });
    expect(wps.paneTools).toEqual(["read_range"]);
    expect(wps.toolGroups().paneTools).toEqual(["read_range"]);
    const office = new WorkbookSession("connection-office-1", { host: "excel" });
    expect(office.paneTools).toBeUndefined();
    expect(office.toolGroups().paneTools).toBeUndefined();
  });

  it("parses a hello that predates both fields", () => {
    const parsed = ClientInfoSchema.parse({ platform: "PC" });
    expect(parsed.runtime).toBe("office");
    expect(parsed.tools).toBeUndefined();
  });
});
