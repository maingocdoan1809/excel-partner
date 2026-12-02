import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { SERVER_TOOLS, TOOL_HOSTS, isKnownToolName, toolGroupsFromEnv } from "../protocol/src/index.js";
import { officeToolCatalog } from "../shared/src/catalog.js";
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
    expect(hostAdapterFor("word", "wps").tools).toContain("edit_doc_text");
    expect(hostAdapterFor("powerpoint", "wps").tools).toContain("edit_slide_text");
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
    const result = await run("read_connected_file", {});
    expect(result).toEqual({ ok: false, error: { code: "unknown_tool", message: "unknown tool 'read_connected_file'" } });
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

describe("tools for a finished dashboard", () => {
  const dataSheet = { name: "Data" };

  it("set_cells writes values, formulas and styles, and reports what the formulas gave", async () => {
    const result = await data("set_cells", { sheet: dataSheet, allowOverwrite: false, cells: {
      A1: { value: "Title", style: { bold: true, fontSize: 18, fontColor: "#FFFFFF", backgroundColor: "#1F4E79", horizontalAlignment: "Center" } },
      B2: { value: 5, style: { numberFormat: "#,##0" }, borders: { all: { style: "solid", weight: "thin", color: "#000000" } } },
      C2: { formula: "=B2*2" },
    } });
    expect(result.cellsWritten).toBe(3);
    expect(result.formulaResults).toEqual({ C2: 10 });
    expect(sheet().Range("A1").Value2).toBe("Title");
    expect(sheet().Range("A1").Font).toMatchObject({ Bold: true, Size: 18 });
    expect(sheet().Range("A1").Interior.Color).toBe(0x794E1F);
    expect(sheet().Range("B2").NumberFormat).toBe("#,##0");
    expect(sheet().Range("B2").meta.borders[8]).toMatchObject({ LineStyle: 1, Weight: 2 });
  });

  it("set_cells refuses to overwrite unless allowed", async () => {
    sheet().Range("A1").Value2 = "mine";
    const refused = await run("set_cells", { sheet: dataSheet, allowOverwrite: false, cells: { A1: { value: "x" } } });
    expect(refused.ok).toBe(false);
    if (!refused.ok) expect(refused.error.code).toBe("would_overwrite");
    expect(sheet().Range("A1").Value2).toBe("mine");
  });

  it("resize_range converts points to WPS's characters and rows to points", async () => {
    await data("resize_range", { sheet: dataSheet, address: "A1:C3", width: { type: "points", value: 75 } });
    expect(sheet().Range("A1:C3").meta.ColumnWidth).toBeCloseTo((100 - 5) / 7);
    await data("resize_range", { sheet: dataSheet, address: "A1:C1", height: { type: "autofit" } });
    expect(sheet().Range("A1:C1").meta.autofitRows).toBe(true);
    await data("resize_range", { sheet: dataSheet, address: "D1:D3", width: { type: "standard" } });
    expect(sheet().Range("D1:D3").meta.ColumnWidth).toBe(8.43);
  });

  it("sheet_view hides gridlines of another sheet and puts the person back; view and zoom need the active sheet", async () => {
    const result = await data("sheet_view", { sheet: { name: "Other" }, showGridlines: false });
    expect(result.applied).toEqual(["showGridlines"]);
    expect(app.ActiveWindow.DisplayGridlines).toBe(false);
    expect(app.ActiveSheet.Name).toBe("Data");
    const refused = await run("sheet_view", { sheet: { name: "Other" }, zoomPercent: 80 });
    expect(refused.ok).toBe(false);
    expect((await data("sheet_view", { sheet: dataSheet, zoomPercent: 80 })).applied).toEqual(["zoomPercent"]);
    expect(app.ActiveWindow.Zoom).toBe(80);
  });

  it("manage_names adds, lists and deletes workbook and sheet names", async () => {
    await data("manage_names", { operation: "add", name: "Total", reference: "Data!$B$2", scope: "workbook" });
    await data("manage_names", { operation: "add", name: "Rate", reference: "=0.07", scope: "Other" });
    const listed = await data("manage_names", { operation: "list", scope: "workbook" });
    expect(listed.names).toEqual([
      { name: "Total", reference: "=Data!$B$2", scope: "workbook", comment: null },
      { name: "Rate", reference: "=0.07", scope: "Other", comment: null },
    ]);
    const clash = await run("manage_names", { operation: "add", name: "Total", reference: "Data!$B$3", scope: "workbook" });
    expect(clash.ok).toBe(false);
    await data("manage_names", { operation: "delete", name: "Rate", scope: "Other" });
    expect((await data("manage_names", { operation: "list", scope: "workbook" })).names).toHaveLength(1);
  });

  it("page_layout sets the print setup", async () => {
    await data("page_layout", { sheet: dataSheet, printArea: "A1:H25", orientation: "landscape", paperSize: "A4", fitToPagesWide: 1, fitToPagesTall: 0, repeatTitleRows: "1:1", rowBreaks: [10] });
    expect(sheet().PageSetup).toMatchObject({ PrintArea: "$A$1:$H$25", Orientation: 2, PaperSize: 9, Zoom: false, FitToPagesWide: 1, FitToPagesTall: false, PrintTitleRows: "$1:$1" });
    expect(sheet().breaks).toEqual(["h10"]);
  });

  it("conditional_format adds a data bar, a value rule and a formula rule, lists them and clears them", async () => {
    await data("conditional_format", { sheet: dataSheet, operation: "add", address: "C2:C9", rule: { type: "dataBar", color: "#5B9BD5", showValue: true } });
    await data("conditional_format", { sheet: dataSheet, operation: "add", address: "C2:C9", rule: { type: "cellValue", operator: "greaterThan", value: 100, format: { fillColor: "#FFC7CE", bold: true } } });
    await data("conditional_format", { sheet: dataSheet, operation: "add", address: "C2:C9", rule: { type: "containsText", text: "late", match: "contains", format: { fontColor: "#9C0006" } } });
    const rules = sheet().conditions("C2:C9").items;
    expect(rules[0]).toMatchObject({ kind: "dataBar", ShowValue: true });
    expect(rules[0].BarColor.Color).toBe(0xD59B5B);
    expect(rules[1]).toMatchObject({ Type: 1, Operator: 5, Formula1: "=100" });
    expect(rules[1].Font.Bold).toBe(true);
    expect(rules[2]).toMatchObject({ Type: 2, Formula1: '=ISNUMBER(SEARCH("late",C2))' });
    const listed = await data("conditional_format", { sheet: dataSheet, operation: "list", address: "C2:C9" });
    expect(listed.rules.map((rule: { type: string }) => rule.type)).toEqual(["DataBar", "CellValue", "Custom"]);
    await data("conditional_format", { sheet: dataSheet, operation: "clear", address: "C2:C9" });
    expect(sheet().conditions("C2:C9").items).toHaveLength(0);
  });

  it("data_validation sets a list, converts ISO dates and reads it back", async () => {
    await data("data_validation", { sheet: dataSheet, address: "D2:D9", operation: "set", ignoreBlanks: true, rule: { type: "list", source: ["North", "South"], inCellDropDown: true }, errorAlert: { style: "stop", message: "pick one" } });
    expect(sheet().validations("D2:D9")).toMatchObject({ Type: 3, Formula1: "North,South", IgnoreBlank: true, ShowError: true, ErrorMessage: "pick one" });
    await data("data_validation", { sheet: dataSheet, address: "E2:E3", operation: "set", ignoreBlanks: true, rule: { type: "date", operator: "greaterThanOrEqual", value1: "2025-01-31" } });
    expect(sheet().validations("E2:E3")).toMatchObject({ Type: 4, Operator: 7, Formula1: "=DATE(2025,1,31)" });
    expect((await data("data_validation", { sheet: dataSheet, address: "D2:D9", operation: "get" })).type).toBe("List");
    await data("data_validation", { sheet: dataSheet, address: "D2:D9", operation: "clear" });
    expect((await data("data_validation", { sheet: dataSheet, address: "D2:D9", operation: "get" })).type).toBe("None");
  });

  it("modify_chart creates a chart beside its data, restyles it, lists it and deletes it", async () => {
    sheet().Range("A1:B3").Value2 = [["Region", "Sales"], ["North", 5], ["South", 7]];
    const created = await data("modify_chart", { operation: "create", sheet: dataSheet, name: "Sales", chartType: "columnClustered", source: "A1:B3", seriesBy: "auto", title: "Sales by region", legend: "bottom", xAxisTitle: "Region", yAxisTitle: "Sales" });
    expect(created).toMatchObject({ operation: "create", name: "Sales" });
    const holder = sheet().charts[0]!;
    expect(holder).toMatchObject({ Name: "Sales", Left: 128 + 20, Top: 0, Width: 480, Height: 288 });
    expect(holder.Chart).toMatchObject({ ChartType: 51, source: "A1:B3", HasTitle: true, HasLegend: true });
    expect(holder.Chart.ChartTitle.Text).toBe("Sales by region");
    expect(holder.Chart.Legend.Position).toBe(-4107);
    expect(holder.Chart.axes[2].AxisTitle.Text).toBe("Sales");
    await data("modify_chart", { operation: "update", name: "Sales", chartType: "line", seriesBy: "rows", source: "A1:B3", newName: "Trend", anchor: "F2" });
    expect(holder).toMatchObject({ Name: "Trend", Left: 5 * 64, Top: 20 });
    expect(holder.Chart).toMatchObject({ ChartType: 4, plotBy: 1 });
    const objects = await data("get_objects", {});
    expect(objects.charts).toEqual([{ sheet: "Data", name: "Trend", chartType: "Line", title: "Sales by region", left: 320, top: 20, width: 480, height: 288 }]);
    await data("modify_chart", { operation: "delete", name: "Trend", seriesBy: "auto" });
    expect(sheet().charts).toHaveLength(0);
  });

  it("modify_chart says which chart kinds WPS cannot draw", async () => {
    const result = await run("modify_chart", { operation: "create", sheet: dataSheet, chartType: "treemap", source: "A1:B3", seriesBy: "auto" });
    expect(result.ok).toBe(false);
    if (!result.ok) expect(result.error.code).toBe("unsupported");
  });
});

describe("inspection tools", () => {
  const dataSheet = { name: "Data" };

  it("check_formula_consistency finds a typed-over formula inside a column of formulas", async () => {
    sheet().Range("A1:A5").Value2 = [[1], [2], [3], [4], [5]];
    for (const row of [1, 2, 3, 5]) sheet().Range(`B${row}`).Value2 = `=A${row}*2`;
    sheet().Range("B4").Value2 = 99;
    const result = await data("check_formula_consistency", { sheet: dataSheet, direction: "columns", limit: 50 });
    expect(result.issues).toEqual([{ sheet: "Data", address: "B4", kind: "hardcoded_value", value: 99, expected: { address: "B1", formula: "=A1*2" } }]);
    expect(result.sheetsScanned).toBe(1);
  });

  it("find_errors scans and reports a clean sheet", async () => {
    sheet().Range("A1:A2").Value2 = [[1], [2]];
    const result = await data("find_errors", { sheet: dataSheet, limit: 100 });
    expect(result).toMatchObject({ totalFound: 0, sheetsScanned: 1, scanTruncated: false });
  });

  it("analyze_range profiles the columns of a table", async () => {
    sheet().Range("A1:B4").Value2 = [["Name", "Qty"], ["a", 1], ["b", 3], ["c", 5]];
    const result = await data("analyze_range", { sheet: dataSheet, address: "A1:B4", mode: "profile", headerRow: true, where: [], groupBy: [], aggregate: [], limit: 50 });
    expect(result).toMatchObject({ sheet: "Data", address: "A1:B4", dataRows: 3, mode: "profile" });
    expect(JSON.stringify(result)).toContain("Qty");
  });

  it("get_cell_ranges returns values and formulas, and groups the styles", async () => {
    sheet().Range("A1:B2").Value2 = [["Item", "Cost"], ["pen", 2]];
    sheet().Range("B2").Formula = "=B2*2";
    await data("format_range", { sheet: dataSheet, address: "A1", format: { bold: true } });
    const result = await data("get_cell_ranges", { sheet: dataSheet, ranges: ["A1:B2"], includeStyles: true, cellLimit: 100 });
    expect(result.dimension).toBe("A1:B2");
    expect(result.cells.A1).toBe("Item");
    expect(result.cells.B2).toEqual([4, "=B2*2"]);
    expect(Object.values(result.styles).some((style: any) => style.bold === true)).toBe(true);
    const plain = await data("get_cell_ranges", { sheet: dataSheet, ranges: ["A1:B2"], includeStyles: false, cellLimit: 100 });
    expect(plain.styles).toBeUndefined();
  });

  it("trace_formula follows what a formula reads", async () => {
    sheet().Range("A1").Value2 = 5;
    sheet().Range("B1").Value2 = "=A1*2";
    const result = await data("trace_formula", { sheet: dataSheet, address: "B1", direction: "precedents", depth: 2, limit: 50 });
    expect(result).toMatchObject({ address: "B1", formula: "=A1*2", direction: "precedents" });
    expect(result.nodes).toEqual([{ direction: "precedents", level: 1, address: "Data!A1", cells: 1, value: 5 }]);
  });
});

describe("tables and shapes", () => {
  const dataSheet = { name: "Data" };

  it("modify_table creates, restyles, lists and removes a table", async () => {
    sheet().Range("A1:B3").Value2 = [["Item", "Cost"], ["pen", 2], ["ink", 5]];
    const created = await data("modify_table", { operation: "create", sheet: dataSheet, name: "Costs", range: "A1:B3", hasHeaders: true, style: "TableStyleMedium9", deleteData: false });
    expect(created).toMatchObject({ operation: "create", name: "Costs", range: "A1:B3" });
    expect(sheet().tables[0]).toMatchObject({ Name: "Costs", headers: 1, TableStyle: "TableStyleMedium9" });
    await data("modify_table", { operation: "update", name: "Costs", newName: "Prices", showTotals: true, resizeTo: "A1:B3", hasHeaders: true, deleteData: false });
    expect(sheet().tables[0]).toMatchObject({ Name: "Prices", ShowTotals: true });
    expect((await data("get_objects", {})).tables).toMatchObject([{ name: "Prices", range: "A1:B3", showTotals: true }]);
    const clash = await run("modify_table", { operation: "create", sheet: dataSheet, name: "Prices", range: "D1:E2", hasHeaders: true, deleteData: false });
    expect(clash.ok).toBe(false);
    expect(await data("modify_table", { operation: "delete", name: "Prices", hasHeaders: true, deleteData: false })).toMatchObject({ dataKept: true });
    expect(sheet().tables).toHaveLength(0);
  });

  it("draws shapes, joins them with a connector and lists the flow", async () => {
    await data("add_shape", { sheet: dataSheet, name: "Start", type: "FlowChartTerminator", text: "Start", left: 10, top: 10, width: 100, height: 40, fillColor: "#C6E0B4" });
    await data("add_shape", { sheet: dataSheet, name: "Step", type: "FlowChartProcess", text: "Do it", left: 10, top: 120, width: 100, height: 40 });
    const start = sheet().shapeList[0];
    expect(start).toMatchObject({ Name: "Start", AutoShapeType: 69 });
    expect(start.Fill.ForeColor.RGB).toBe(0xB4E0C6);
    expect(start.TextFrame2.TextRange.Text).toBe("Start");
    const connector = await data("add_connector", { sheet: dataSheet, from: "Start", to: "Step", fromSide: "auto", toSide: "auto", connectorType: "Straight", arrow: "end", dash: "solid" });
    expect(connector).toMatchObject({ fromSide: "bottom", toSide: "top", fromSite: 2, toSite: 0 });
    const line = sheet().shapeList[2];
    expect(line.ConnectorFormat).toMatchObject({ BeginConnectionSite: 3, EndConnectionSite: 1 }); // VBA counts sites from 1
    expect(line.Line.EndArrowheadStyle).toBe(2);
    const listed = await data("list_shapes", { sheet: dataSheet, offset: 0, limit: 200 });
    expect(listed.count).toBe(3);
    expect(listed.shapes.map((shape: any) => [shape.name, shape.type])).toEqual([["Start", "FlowChartTerminator"], ["Step", "FlowChartProcess"], [line.Name, "Line"]]);
    expect(listed.shapes[2].connection).toMatchObject({ from: { name: "Start", site: 2 }, to: { name: "Step", site: 0 }, connectorType: "Straight", endArrow: "Triangle" });
    expect(listed.validation.issues).toEqual([]);
    expect(await data("validate_flowchart", { sheet: dataSheet, maxShapes: 1000 })).toMatchObject({ status: "no_issues_in_checked_geometry", shapeCount: 3 });
  });

  it("uses a shape's name as its id when WPS reports none, so two shapes are never taken for one", async () => {
    await data("add_shape", { sheet: dataSheet, name: "One", type: "FlowChartProcess", left: 0, top: 0, width: 80, height: 30 });
    await data("add_shape", { sheet: dataSheet, name: "Two", type: "FlowChartProcess", left: 0, top: 100, width: 80, height: 30 });
    await data("add_connector", { sheet: dataSheet, name: "Link", from: "One", to: "Two", fromSide: "auto", toSide: "auto", connectorType: "Straight", arrow: "end", dash: "solid" });
    for (const shape of sheet().shapeList) shape.Id = undefined;
    const listed = await data("list_shapes", { sheet: dataSheet, offset: 0, limit: 200 });
    expect(listed.shapes.map((shape: any) => shape.id)).toEqual(["One", "Two", "Link"]);
    expect(listed.shapes[2].connection).toMatchObject({ from: { id: "One" }, to: { id: "Two" } });
    expect(listed.validation.issues).toEqual([]);
  });

  it("update_shape and delete_shapes change and remove shapes by name; a line takes only outline changes", async () => {
    await data("add_shape", { sheet: dataSheet, name: "Box", type: "Rectangle", text: "old", left: 0, top: 0, width: 50, height: 20 });
    expect(await data("update_shape", { sheet: dataSheet, name: "Box", newName: "Panel", text: "new", width: 80 })).toMatchObject({ name: "Panel", text: "new", width: 80, left: 0 });
    await data("add_line", { sheet: dataSheet, from: "A1", to: "C3", arrow: "end", dash: "dash", color: "#FF0000", weight: 2 });
    const line = sheet().shapeList[1];
    expect(line.Line).toMatchObject({ DashStyle: 4, Weight: 2 });
    const refused = await run("update_shape", { sheet: dataSheet, name: line.Name, text: "no" });
    expect(refused.ok).toBe(false);
    expect(await data("delete_shapes", { sheet: dataSheet, names: ["Panel", "Missing"] })).toEqual({ sheet: "Data", deleted: ["Panel"], notFound: ["Missing"] });
    expect(sheet().shapeList).toHaveLength(1);
  });
});

describe("files between the bridge and WPS", () => {
  const dataSheet = { name: "Data" };

  it("declares that it opens files by path", () => {
    expect(wpsExcelHost.readsLocalFiles).toBe(true);
  });

  it("insert_image puts the picture from the file on the sheet, fitted into an anchor", async () => {
    const input = { sheet: dataSheet, anchor: "B2:C3", name: "Logo", imagePath: "C:\\scratch\\a.png", imageBase64: "", mimeType: "image/png", sourceLabel: "a.png", alt_text: "A logo" };
    const result = await data("insert_image", input);
    const picture = sheet().shapeList[0];
    expect(picture).toMatchObject({ Name: "Logo", path: "C:\\scratch\\a.png", AlternativeText: "A logo", LockAspectRatio: true });
    expect(result).toMatchObject({ name: "Logo", source: "a.png" });
    expect(picture.Left).toBeGreaterThanOrEqual(64);
    expect(picture.Width).toBeLessThanOrEqual(128);
    const again = await run("insert_image", input);
    expect(again.ok).toBe(false);
    const withoutFile = await run("insert_image", { ...input, name: "Other", imagePath: undefined });
    expect(withoutFile.ok).toBe(false);
  });

  it("insert_sheets_from_file copies the sheets after the chosen one, keeps the person where they were and closes the file", async () => {
    const book = app.addClosedWorkbook("C:\\scratch\\b.xlsx", ["Main", "Extra"]);
    const result = await data("insert_sheets_from_file", { filePath: "C:\\scratch\\b.xlsx", position: "after", afterSheet: "Data" });
    expect(result).toEqual({ inserted: ["Main", "Extra"], count: 2 });
    expect(app.ActiveWorkbook.sheets.map((s) => s.Name)).toEqual(["Data", "Main", "Extra", "Other"]);
    expect(book.closed).toBe(true);
    expect(app.ActiveWorkbook).not.toBe(book);
    expect(app.ActiveSheet.Name).toBe("Data");
  });

  it("insert_sheets_from_file takes only the named sheets, at the beginning or the end", async () => {
    app.addClosedWorkbook("C:\\scratch\\b.xlsx", ["Main", "Extra"]);
    await data("insert_sheets_from_file", { filePath: "C:\\scratch\\b.xlsx", sheets: ["Extra"], position: "beginning" });
    await data("insert_sheets_from_file", { filePath: "C:\\scratch\\b.xlsx", sheets: ["Main"], position: "end" });
    expect(app.ActiveWorkbook.sheets.map((s) => s.Name)).toEqual(["Extra", "Data", "Other", "Main"]);
    const missing = await run("insert_sheets_from_file", { filePath: "C:\\scratch\\b.xlsx", position: "after", afterSheet: "Nope" });
    expect(missing.ok).toBe(false);
  });

  it("read_range_image renders the range through a chart, removes the chart, and names the file for the bridge", async () => {
    sheet().Range("A1:B2").Value2 = [[1, 2], [3, 4]];
    const result = await data("read_range_image", { sheet: dataSheet, address: "A1:B2", exportPath: "C:\\scratch\\r.png" });
    expect(result).toEqual({ sheet: "Data", address: "A1:B2", image: { mimeType: "image/png", path: "C:\\scratch\\r.png" } });
    expect(app.exported).toEqual([{ path: "C:\\scratch\\r.png", type: "PNG", pasted: true }]);
    expect(app.events).toEqual(["copy", "chart"]); // copied before the chart exists, or the chart is what gets copied
    expect(sheet().charts).toHaveLength(0);
    expect(app.CutCopyMode).toBe(false);
    const withoutPath = await run("read_range_image", { sheet: dataSheet, address: "A1:B2" });
    expect(withoutPath.ok).toBe(false);
  });
});

describe("parity with the Excel tools", () => {
  const dataSheet = { name: "Data" };

  it("leaves no Excel tool without an answer: the pane runs it, or the bridge does", () => {
    const excelTools = Object.keys(TOOL_HOSTS).filter((tool) => TOOL_HOSTS[tool]!.includes("excel"));
    const unanswered = excelTools.filter((tool) => !wpsExcelHost.tools!.includes(tool) && !(SERVER_TOOLS as readonly string[]).includes(tool));
    expect(unanswered).toEqual([]);
  });

  it("describes execute_office_js to a WPS pane as WPS script, not Office.js", () => {
    const office = officeToolCatalog("excel", true, {}).find((tool) => tool.name === "execute_office_js")!;
    const wps = officeToolCatalog("excel", true, toolGroupsFromEnv({ EXCEL_RUNTIME: "wps" })).find((tool) => tool.name === "execute_office_js")!;
    expect(office.description).toContain("Office.js");
    expect(wps.description).toContain("WPS");
    expect(JSON.stringify(office.inputSchema)).toContain("Excel.RequestContext");
    expect(JSON.stringify(wps.inputSchema)).not.toContain("Excel.RequestContext");
    expect(JSON.stringify(wps.inputSchema)).toContain("Application");
  });

  it("execute_office_js runs code against Application, workbook and sheet", async () => {
    sheet().Range("A1").Value2 = 7;
    const result = await data("execute_office_js", { code: "sheet.Range('B1').Value2 = sheet.Range('A1').Value2 * 2; return { name: workbook.Name, b1: sheet.Range('B1').Value2, same: Application.ActiveSheet === sheet };" });
    expect(result).toEqual({ result: { name: "fake.xlsx", b1: 14, same: true } });
    expect(sheet().Range("B1").Value2).toBe(14);
    expect(await data("execute_office_js", { code: "" + "return undefined;" })).toEqual({ result: null });
  });

  it("execute_office_js reports code that does not compile, does not serialise or returns too much", async () => {
    const broken = await run("execute_office_js", { code: "return (" });
    expect(broken.ok).toBe(false);
    if (!broken.ok) expect(broken.error.code).toBe("invalid_arguments");
    const circular = await run("execute_office_js", { code: "const a = {}; a.self = a; return a;" });
    expect(circular.ok).toBe(false);
    const big = await run("execute_office_js", { code: "return 'x'.repeat(40000);" });
    expect(big.ok).toBe(false);
    if (!big.ok) expect(big.error.code).toBe("size_limit_exceeded");
    const thrown = await run("execute_office_js", { code: "throw new Error('WPS said no');" });
    expect(thrown).toMatchObject({ ok: false, error: { code: "office_error", message: "WPS said no" } });
  });

  const cases = () => {
    sheet().Range("A1:C4").Value2 = [["ID", "Case", "Result"], ["TC-1", "Login", null], ["TC-2", "Logout", "old"], ["TC-3", "Search", null]];
  };

  it("record_test_results writes into the columns named by the header, by row number", async () => {
    cases();
    const result = await data("record_test_results", { sheet: "Data", headerRow: 1, results: [{ row: 2, values: { result: "Pass" } }, { row: 4, values: { Result: "Fail" } }], addMissingColumns: true, allowOverwrite: false });
    expect(result).toMatchObject({ rowsUpdated: 2, cellsWritten: 2, addedColumns: [], columns: { result: "C" } });
    expect(sheet().Range("C2").Value2).toBe("Pass");
    expect(sheet().Range("C4").Value2).toBe("Fail");
  });

  it("record_test_results adds a missing column after the last header, in the look of its neighbour", async () => {
    cases();
    sheet().Range("C1").Font.Bold = true;
    const result = await data("record_test_results", { sheet: "Data", headerRow: 1, results: [{ row: 2, values: { Evidence: "ok" } }], addMissingColumns: true, allowOverwrite: false });
    expect(result).toMatchObject({ addedColumns: ["Evidence (D)"], columns: { Evidence: "D" } });
    expect(sheet().Range("D1").Value2).toBe("Evidence");
    expect(sheet().Range("D2").Value2).toBe("ok");
    expect(sheet().Range("D1").Font.Bold).toBe(true);
  });

  it("record_test_results refuses to overwrite what it did not write, and updates its own cells without asking", async () => {
    cases();
    const refused = await run("record_test_results", { sheet: "Data", headerRow: 1, results: [{ row: 3, values: { Result: "Pass" } }], addMissingColumns: true, allowOverwrite: false });
    expect(refused).toMatchObject({ ok: false, error: { code: "would_overwrite" } });
    expect(sheet().Range("C3").Value2).toBe("old");
    await data("record_test_results", { sheet: "Data", headerRow: 1, results: [{ row: 2, values: { Result: "Đang test" } }], addMissingColumns: true, allowOverwrite: false });
    await data("record_test_results", { sheet: "Data", headerRow: 1, results: [{ row: 2, values: { Result: "Pass" } }], addMissingColumns: true, allowOverwrite: false });
    expect(sheet().Range("C2").Value2).toBe("Pass");
    await data("record_test_results", { sheet: "Data", headerRow: 1, results: [{ row: 3, values: { Result: "Pass" } }], addMissingColumns: true, allowOverwrite: true });
    expect(sheet().Range("C3").Value2).toBe("Pass");
  });

  it("record_test_results stores text that looks like a formula as text, and rejects bad rows, headers and sheets", async () => {
    cases();
    await data("record_test_results", { sheet: "Data", headerRow: 1, results: [{ row: 2, values: { Result: "=1+1" } }], addMissingColumns: true, allowOverwrite: false });
    expect(sheet().Range("C2").Value2).toBe("'=1+1");
    const header = await run("record_test_results", { sheet: "Data", headerRow: 1, results: [{ row: 1, values: { Result: "x" } }], addMissingColumns: true, allowOverwrite: false });
    expect(header).toMatchObject({ ok: false, error: { code: "invalid_arguments" } });
    const noColumn = await run("record_test_results", { sheet: "Data", headerRow: 1, results: [{ row: 4, values: { Nope: "x" } }], addMissingColumns: false, allowOverwrite: false });
    expect(noColumn).toMatchObject({ ok: false, error: { code: "invalid_arguments" } });
    expect(await run("record_test_results", { sheet: "Missing", headerRow: 1, results: [{ row: 2, values: { Result: "x" } }], addMissingColumns: true, allowOverwrite: false })).toMatchObject({ ok: false, error: { code: "sheet_not_found" } });
    expect(await run("record_test_results", { sheet: "Other", headerRow: 1, results: [{ row: 2, values: { Result: "x" } }], addMissingColumns: true, allowOverwrite: false })).toMatchObject({ ok: false, error: { code: "range_not_found" } });
  });
});
