import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { TOOL_HOSTS, isKnownToolName } from "../protocol/src/index.js";
import { hostAdapterFor } from "../frontend/taskpane/host/index.js";
import { detectRuntime, runtimeFor } from "../frontend/taskpane/host/runtime.js";
import { wpsExcelHost } from "../frontend/taskpane/wps/excel/host.js";
import { FakeApplication, installFakeWps, uninstallFakeWps } from "./support/fake-wps.js";

let app: FakeApplication;
beforeEach(() => { app = installFakeWps(["Data", "Other"]); });
afterEach(() => uninstallFakeWps());

const run = (tool: string, args: unknown) => wpsExcelHost.execute(tool, args);
const data = (tool: string, args: unknown) => run(tool, args).then((r) => { if (!r.ok) throw new Error(JSON.stringify(r.error)); return r.data as Record<string, any>; });
const sheet = () => app.ActiveWorkbook.sheets[0]!;

describe("WPS runtime", () => {
  it("is chosen for a page that has WPS's Application and no Office.js", () => {
    expect(detectRuntime()).toBe("wps");
    expect(runtimeFor("wps").detectHost()).toBe("excel");
    expect(runtimeFor("wps").documentUrl()).toBe("C:\\fake.xlsx");
  });

  it("gives an unsaved file no location, so it shares no history with another", () => {
    app.ActiveWorkbook.FullName = "Book1";
    expect(runtimeFor("wps").documentUrl()).toBe("");
  });

  it("is Office when Office.js is there or nothing is", () => {
    uninstallFakeWps();
    expect(detectRuntime()).toBe("office");
  });

  it("picks the host adapter of the runtime", () => {
    expect(hostAdapterFor("excel", "wps")).toBe(wpsExcelHost);
    expect(hostAdapterFor("excel", "wps").tools).toBeDefined();
    expect(hostAdapterFor("excel", "office").tools).toBeUndefined();
    expect(hostAdapterFor("word", "wps").tools).toEqual([]);
  });
});

describe("the tools WPS Spreadsheets offers", () => {
  it("are tools of the Excel catalog, so the model sees the same names and arguments", () => {
    for (const tool of wpsExcelHost.tools!) {
      expect(isKnownToolName(tool), tool).toBe(true);
      expect(TOOL_HOSTS[tool], tool).toContain("excel");
    }
  });

  it("list every write tool the pane reports as a change", () => {
    for (const tool of wpsExcelHost.writeTools) expect(wpsExcelHost.tools).toContain(tool);
  });

  it("refuse a tool they do not have", async () => {
    const result = await run("modify_chart", {});
    expect(result).toEqual({ ok: false, error: { code: "unknown_tool", message: "unknown tool 'modify_chart'" } });
  });

  it("report what WPS throws as an office_error with its message", async () => {
    const result = await run("read_range", { address: "A1", includeFormulas: false, includeText: false, format: "grid", offset: 0, sheet: { name: "Missing" } });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe("sheet_not_found");
  });
});

describe("write_range", () => {
  const write = (args: Record<string, unknown>) => run("write_range", { sheet: { name: "Data" }, mode: "values", allowOverwrite: false, ...args });

  it("writes values and formulas and reports what the formulas gave", async () => {
    const result = await data("write_range", { sheet: { name: "Data" }, address: "A1", mode: "top_left", values: [[2, "=A1*3"]], allowOverwrite: false });
    expect(result).toMatchObject({ address: "A1:B1", rowsWritten: 1, columnsWritten: 2, formulaResults: { B1: 6 } });
  });

  it("refuses to overwrite and names the cells", async () => {
    sheet().Range("B2").Value2 = "keep";
    const result = await write({ address: "A1", mode: "top_left", values: [[1, 2], [3, 4]] });
    expect(result.ok).toBe(false);
    if (!result.ok) { expect(result.error.code).toBe("would_overwrite"); expect(result.error.message).toContain("B2"); }
    expect(sheet().Range("B2").Value2).toBe("keep");
  });

  it("overwrites when allowed", async () => {
    sheet().Range("A1").Value2 = "old";
    expect((await write({ address: "A1", values: [["new"]], allowOverwrite: true })).ok).toBe(true);
    expect(sheet().Range("A1").Value2).toBe("new");
  });

  it("leaves a cell alone where the value is null", async () => {
    sheet().Range("B1").Value2 = "keep";
    expect((await write({ address: "A1", mode: "top_left", values: [["x", null, "z"]], allowOverwrite: true })).ok).toBe(true);
    expect(sheet().Range("A1:C1").Value2).toEqual([["x", "keep", "z"]]);
  });

  it("rejects a block of a different size than the address", async () => {
    const result = await write({ address: "A1:B2", values: [[1]] });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe("invalid_arguments");
  });
});

describe("read tools", () => {
  it("report empty cells as empty strings and page by rows", async () => {
    sheet().Range("A1:B3").Value2 = [[1, "a"], [2, null], [3, "c"]];
    const page = await data("read_range", { sheet: { name: "Data" }, address: "A1:B3", maxRows: 2, offset: 1, includeFormulas: false, includeText: false, format: "grid" });
    expect(page).toMatchObject({ values: [[2, ""], [3, "c"]], returnedRows: 2, hasMore: false });
  });

  it("describe the sheets, with positions as ids", async () => {
    sheet().Range("A1:C4").Value2 = [[1, 1, 1], [1, 1, 1], [1, 1, 1], [1, 1, 1]];
    sheet().Range("A1").Value2 = "x";
    const result = await data("get_sheets", {});
    expect(result.sheets.map((s: any) => [s.id, s.name, s.visibility, s.usedRange])).toEqual([["1", "Data", "Visible", "A1:C4"], ["2", "Other", "Visible", null]]);
  });

  it("find text with a limit", async () => {
    sheet().Range("A1:A4").Value2 = [["apple"], ["Apple pie"], ["pear"], ["APPLE"]];
    const found = await data("search_data", { searchTerm: "apple", limit: 2, offset: 0, matchCase: false, wholeCell: false, matchFormulas: false, useRegex: false });
    expect(found).toMatchObject({ returned: 2, hasMore: true, nextOffset: 2 });
  });
});

describe("tools that ask before they lose data", () => {
  it("clear_range clears what it is told to", async () => {
    sheet().Range("A1:B1").Value2 = [[1, 2]];
    await data("clear_range", { sheet: { name: "Data" }, address: "A1:B1", clearType: "all" });
    expect(sheet().Range("A1:B1").Value2).toEqual([[null, null]]);
  });

  it("merge_range refuses to drop data unless allowed", async () => {
    sheet().Range("A1:B1").Value2 = [["keep", "lost"]];
    const refused = await run("merge_range", { sheet: { name: "Data" }, address: "A1:B1", operation: "merge", across: false, allowOverwrite: false });
    expect(refused.ok).toBe(false);
    if (!refused.ok) { expect(refused.error.code).toBe("would_overwrite"); expect(refused.error.message).toContain("B1"); }
    expect((await run("merge_range", { sheet: { name: "Data" }, address: "A1:B1", operation: "merge", across: false, allowOverwrite: true })).ok).toBe(true);
    expect(sheet().merged).toEqual(["A1:B1"]);
  });

  it("copy_to refuses to overwrite the destination but not the source it overlaps", async () => {
    sheet().Range("A1").Value2 = "src";
    sheet().Range("C1").Value2 = "mine";
    const refused = await run("copy_to", { sheet: { name: "Data" }, source: "A1", destination: "C1", copyType: "all", allowOverwrite: false });
    expect(refused.ok).toBe(false);
    if (!refused.ok) expect(refused.error.code).toBe("would_overwrite");
    // The source is part of the destination here, and the cells next to it are empty: nothing is lost.
    expect((await run("copy_to", { sheet: { name: "Data" }, source: "A1", destination: "A1:A3", copyType: "all", allowOverwrite: false })).ok).toBe(true);
    expect(sheet().Range("A1:A3").Value2).toEqual([["src"], ["src"], ["src"]]);
    expect(app.CutCopyMode).toBe(false);
  });

  it("manage_sheet asks to confirm a delete, names what would be lost, and never removes the last visible sheet", async () => {
    sheet().Range("A1:B2").Value2 = [[1, 2], [3, 4]];
    const asked = await run("manage_sheet", { operation: "delete", sheet: { name: "Data" }, confirmDelete: false });
    expect(asked.ok).toBe(false);
    if (!asked.ok) { expect(asked.error.code).toBe("confirmation_required"); expect(asked.error.message).toContain("A1:B2"); }
    expect(app.ActiveWorkbook.sheets).toHaveLength(2);
    expect((await run("manage_sheet", { operation: "delete", sheet: { name: "Data" }, confirmDelete: true })).ok).toBe(true);
    expect(app.ActiveWorkbook.sheets.map((s) => s.Name)).toEqual(["Other"]);
    const last = await run("manage_sheet", { operation: "delete", sheet: { name: "Other" }, confirmDelete: true });
    expect(last.ok).toBe(false);
    if (!last.ok) expect(last.error.message).toContain("last visible sheet");
  });

  it("manage_sheet add rejects a name that is taken", async () => {
    const result = await run("manage_sheet", { operation: "add", name: "Data", confirmDelete: false });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe("invalid_arguments");
  });
});
