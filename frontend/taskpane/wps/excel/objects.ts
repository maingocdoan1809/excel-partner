import { CHART_TYPES, type ChartTypeName, type GetObjectsInput, type ModifyChartInput, type ModifyPivotTableInput, type ModifyTableInput } from "../../../../protocol/src/index.js";
import { ToolFailure } from "../../executor/common.js";
import { attempt, type WpsObject } from "../api.js";
import { addressOf, collection, findSheet, itemsOf, rangeOf, readValues, sheetOf, visibilityOf, workbook, worksheets } from "./model.js";

/** VBA's `XlChartType` for the chart kinds WPS draws; the newer Office chart kinds (waterfall, treemap, ...) have no number there. */
const XL_CHART_TYPE: Partial<Record<ChartTypeName, number>> = {
  columnClustered: 51, columnStacked: 52, columnStacked100: 53, barClustered: 57, barStacked: 58, barStacked100: 59,
  line: 4, lineMarkers: 65, lineStacked: 63, area: 1, areaStacked: 76, areaStacked100: 77,
  pie: 5, pieExploded: 69, doughnut: -4120, scatter: -4169, scatterLines: 75, scatterLinesMarkers: 74, scatterSmooth: 72,
  bubble: 15, radar: -4151, radarMarkers: 81, radarFilled: 82, stockHLC: 88, stockOHLC: 89,
};
const CHART_TYPE_NAME = new Map(Object.entries(XL_CHART_TYPE).map(([name, code]) => [code, CHART_TYPES[name as ChartTypeName]]));
const LEGEND = { top: -4160, bottom: -4107, left: -4131, right: -4152 } as const;
const PLOT_BY = { rows: 1, columns: 2 } as const;
const CATEGORY_AXIS = 1, VALUE_AXIS = 2;
const DEFAULT_WIDTH = 480, DEFAULT_HEIGHT = 288, GAP = 20;

/** `Sheet1!A1:D10` / `'My Sheet'!A1:D10` is that range; a bare address lives on `fallback`. */
function rangeFromSource(fallback: WpsObject, source: string): WpsObject {
  const bang = source.lastIndexOf("!");
  if (bang === -1) return rangeOf(fallback, source);
  const raw = source.slice(0, bang);
  const name = raw.startsWith("'") && raw.endsWith("'") ? raw.slice(1, -1).replace(/''/g, "'") : raw;
  const sheet = findSheet(name);
  if (!sheet) throw new ToolFailure("sheet_not_found", `there is no sheet named '${name}'`);
  return rangeOf(sheet, source.slice(bang + 1));
}

function chartsOf(sheet: WpsObject): Array<{ holder: WpsObject; chart: WpsObject }> {
  return itemsOf(sheet, "ChartObjects").map((holder) => ({ holder, chart: holder.Chart }));
}

function locateChart(ref: ModifyChartInput["sheet"], name: string): { sheet: WpsObject; holder: WpsObject; chart: WpsObject } {
  for (const sheet of ref ? [sheetOf(ref)] : worksheets()) {
    const hit = chartsOf(sheet).find(({ holder }) => String(holder.Name) === name);
    if (hit) return { sheet, ...hit };
  }
  throw new ToolFailure("invalid_arguments", `chart '${name}' not found${ref ? " on that sheet" : ""}; list charts with get_objects`);
}

export async function getObjects(input: GetObjectsInput): Promise<unknown> {
  const sheets = input.sheet ? [sheetOf(input.sheet)] : worksheets().filter((sheet) => visibilityOf(sheet) === "Visible");
  const keep = (name: string) => !input.name || name === input.name;
  const charts = sheets.flatMap((sheet) => chartsOf(sheet).filter(({ holder }) => keep(String(holder.Name))).map(({ holder, chart }) => ({
    sheet: String(sheet.Name),
    name: String(holder.Name),
    chartType: CHART_TYPE_NAME.get(Number(chart.ChartType)) ?? String(chart.ChartType),
    title: attempt(() => (chart.HasTitle ? String(chart.ChartTitle.Text) : null), null),
    left: Math.round(Number(holder.Left)), top: Math.round(Number(holder.Top)), width: Math.round(Number(holder.Width)), height: Math.round(Number(holder.Height)),
  })));
  const tables = sheets.flatMap((sheet) => itemsOf(sheet, "ListObjects").filter((table) => keep(String(table.Name))).map((table) => ({
    sheet: String(sheet.Name),
    name: String(table.Name),
    range: addressOf(table.Range),
    style: attempt(() => String(table.TableStyle?.Name ?? table.TableStyle ?? ""), ""),
    showTotals: attempt(() => Boolean(table.ShowTotals), false),
    showHeaders: attempt(() => Boolean(table.ShowHeaders), true),
    showFilterButton: attempt(() => Boolean(table.ShowAutoFilter), false),
    bandedRows: attempt(() => Boolean(table.ShowTableStyleRowStripes), false),
  })));
  const pivotTables = sheets.flatMap((sheet) => attempt(() => itemsOf(sheet, "PivotTables"), []).filter((pivot) => keep(String(pivot.Name))).map((pivot) => ({
    sheet: String(sheet.Name), name: String(pivot.Name), range: attempt(() => addressOf(pivot.TableRange1), ""),
    rows: fieldNames(pivot, "RowFields"), columns: fieldNames(pivot, "ColumnFields"), filters: fieldNames(pivot, "PageFields"),
    values: attempt(() => itemsOf(pivot, "DataFields").map((field) => ({ field: String(field.SourceName ?? field.Name), summarizeBy: SUMMARY_NAME.get(Number(field.Function)) ?? String(field.Function) })), []),
  })));
  return { charts, pivotTables, tables };
}

function styleChart(chart: WpsObject, holder: WpsObject, sheet: WpsObject, input: ModifyChartInput): void {
  if (input.title !== undefined) {
    chart.HasTitle = input.title !== "";
    if (input.title !== "") chart.ChartTitle.Text = input.title;
  }
  if (input.anchor) {
    const cell = rangeOf(sheet, input.anchor);
    holder.Left = cell.Left;
    holder.Top = cell.Top;
  }
  if (input.width !== undefined) holder.Width = input.width;
  if (input.height !== undefined) holder.Height = input.height;
  if (input.legend) {
    chart.HasLegend = input.legend !== "none";
    if (input.legend !== "none") chart.Legend.Position = LEGEND[input.legend];
  }
  if (input.xAxisTitle !== undefined) {
    const axis = chart.Axes(CATEGORY_AXIS);
    axis.HasTitle = true;
    axis.AxisTitle.Text = input.xAxisTitle;
  }
  if (input.yAxisTitle !== undefined) {
    const axis = chart.Axes(VALUE_AXIS);
    axis.HasTitle = true;
    axis.AxisTitle.Text = input.yAxisTitle;
  }
}

function chartCode(name: ChartTypeName): number {
  const code = XL_CHART_TYPE[name];
  if (code === undefined) throw new ToolFailure("unsupported", `WPS Spreadsheets cannot draw a '${name}' chart; use one of: ${Object.keys(XL_CHART_TYPE).join(", ")}`);
  return code;
}

function setSource(chart: WpsObject, range: WpsObject, seriesBy: ModifyChartInput["seriesBy"]): void {
  if (seriesBy === "auto") chart.SetSourceData(range);
  else chart.SetSourceData(range, PLOT_BY[seriesBy]);
}

export async function modifyChart(input: ModifyChartInput): Promise<unknown> {
  if (input.operation === "create") {
    const sheet = sheetOf(input.sheet);
    const name = input.name ?? `Chart_${Math.random().toString(36).slice(2, 7)}`;
    if (chartsOf(sheet).some(({ holder }) => String(holder.Name) === name)) throw new ToolFailure("invalid_arguments", `a chart named '${name}' already exists on this sheet`);
    const code = chartCode(input.chartType!);
    const source = rangeFromSource(sheet, input.source!);
    // With no anchor the chart sits to the right of its data, where it does not cover it.
    const anchor = input.anchor ? rangeOf(sheet, input.anchor) : null;
    const left = anchor ? Number(anchor.Left) : Number(source.Left) + Number(source.Width) + GAP;
    const top = anchor ? Number(anchor.Top) : Number(source.Top);
    const holder = collection(sheet, "ChartObjects").Add(left, top, input.width ?? DEFAULT_WIDTH, input.height ?? DEFAULT_HEIGHT);
    const chart = holder.Chart;
    chart.ChartType = code;
    setSource(chart, source, input.seriesBy);
    holder.Name = name;
    styleChart(chart, holder, sheet, { ...input, anchor: undefined, width: undefined, height: undefined });
    return { operation: "create", sheet: String(sheet.Name), name, chartType: input.chartType };
  }

  const { sheet, holder, chart } = locateChart(input.sheet, input.name!);
  if (input.operation === "delete") {
    holder.Delete();
    return { operation: "delete", sheet: String(sheet.Name), name: input.name };
  }
  if (input.chartType) chart.ChartType = chartCode(input.chartType);
  if (input.source) setSource(chart, rangeFromSource(sheet, input.source), input.seriesBy);
  styleChart(chart, holder, sheet, input);
  if (input.newName) holder.Name = input.newName;
  return { operation: "update", sheet: String(sheet.Name), name: input.newName ?? input.name };
}

/* -------------------------------------------------------------------------- */
/* Tables (WPS calls them list objects)                                        */
/* -------------------------------------------------------------------------- */

const SOURCE_RANGE = 1, HAS_HEADERS = 1, NO_HEADERS = 2;

function findTable(name: string): { sheet: WpsObject; table: WpsObject } | null {
  for (const sheet of worksheets()) {
    const table = itemsOf(sheet, "ListObjects").find((item) => String(item.Name) === name);
    if (table) return { sheet, table };
  }
  return null;
}

function styleTable(table: WpsObject, input: ModifyTableInput): void {
  if (input.style) table.TableStyle = input.style;
  if (input.showTotals !== undefined) table.ShowTotals = input.showTotals;
  if (input.bandedRows !== undefined) table.ShowTableStyleRowStripes = input.bandedRows;
  if (input.showFilterButton !== undefined) table.ShowAutoFilter = input.showFilterButton;
}

export async function modifyTable(input: ModifyTableInput): Promise<unknown> {
  if (input.operation === "create") {
    const sheet = sheetOf(input.sheet);
    if (input.name && findTable(input.name)) throw new ToolFailure("invalid_arguments", `a table named '${input.name}' already exists`);
    const table = collection(sheet, "ListObjects").Add(SOURCE_RANGE, rangeOf(sheet, input.range!), undefined, input.hasHeaders ? HAS_HEADERS : NO_HEADERS);
    if (input.name) table.Name = input.name;
    styleTable(table, input);
    return { operation: "create", sheet: String(sheet.Name), name: String(table.Name), range: addressOf(table.Range) };
  }
  const found = findTable(input.name!);
  if (!found) throw new ToolFailure("invalid_arguments", `table '${input.name}' not found; list them with get_objects`);
  const { sheet, table } = found;
  if (input.operation === "delete") {
    if (input.deleteData) table.Delete(); else table.Unlist();
    return { operation: "delete", name: input.name, dataKept: !input.deleteData };
  }
  if (input.resizeTo) table.Resize(rangeOf(sheet, input.resizeTo));
  styleTable(table, input);
  if (input.newName) table.Name = input.newName;
  return { operation: "update", name: input.newName ?? input.name };
}

/* -------------------------------------------------------------------------- */
/* Pivot tables                                                                */
/* -------------------------------------------------------------------------- */

/** VBA's `XlConsolidationFunction`. */
const SUMMARY = { sum: -4157, count: -4112, average: -4106, max: -4136, min: -4139, product: -4149, countNumbers: -4113, standardDeviation: -4155, variance: -4164 } as const;
const SUMMARY_NAME = new Map<number, string>(Object.entries(SUMMARY).map(([name, code]) => [code, name]));
const SUMMARY_TITLE = { sum: "Sum", count: "Count", average: "Average", max: "Max", min: "Min", product: "Product", countNumbers: "Count Numbers", standardDeviation: "StdDev", variance: "Var" } as const;
/** `XlPivotFieldOrientation`. */
const HIDDEN = 0, ROW = 1, COLUMN = 2, PAGE = 3;

/** The fields of one area of a pivot table; the "Values" header that stands for several data fields is not a field of the data. */
const fieldNames = (pivot: WpsObject, group: string): string[] => {
  const valuesHeader = attempt(() => String(pivot.DataPivotField?.Name ?? ""), "");
  return attempt(() => itemsOf(pivot, group).map((field) => String(field.Name)).filter((name) => name !== valuesHeader || valuesHeader === ""), []);
};

function findPivot(name: string): { sheet: WpsObject; pivot: WpsObject } | null {
  for (const sheet of worksheets()) {
    const pivot = attempt(() => itemsOf(sheet, "PivotTables"), []).find((item) => String(item.Name) === name);
    if (pivot) return { sheet, pivot };
  }
  return null;
}

function pivotField(pivot: WpsObject, name: string): WpsObject {
  const fields = pivot.PivotFields;
  return typeof fields === "function" ? fields.call(pivot, name) : fields.Item(name);
}

function assertFields(requested: string[], available: string[]): void {
  const missing = requested.filter((field) => !available.includes(field));
  if (missing.length > 0) throw new ToolFailure("invalid_arguments", `unknown pivot field(s): ${missing.join(", ")}`, { availableFields: available });
}

function addFields(pivot: WpsObject, input: ModifyPivotTableInput): void {
  for (const [fields, orientation] of [[input.rows, ROW], [input.columns, COLUMN], [input.filters, PAGE]] as const) {
    for (const field of fields ?? []) pivotField(pivot, field).Orientation = orientation;
  }
  for (const value of input.values ?? []) {
    pivot.AddDataField(pivotField(pivot, value.field), value.label ?? `${SUMMARY_TITLE[value.summarizeBy]} of ${value.field}`, SUMMARY[value.summarizeBy]);
  }
}

export async function modifyPivotTable(input: ModifyPivotTableInput): Promise<unknown> {
  const existing = findPivot(input.name);
  if (input.operation === "create") {
    if (existing) throw new ToolFailure("invalid_arguments", `a pivot table named '${input.name}' already exists`);
    const sheet = sheetOf(input.sheet);
    const source = rangeFromSource(sheet, input.source!);
    const fields = (readValues(source.Rows.Item(1))[0] ?? []).map((value) => String(value));
    assertFields([...(input.rows ?? []), ...(input.columns ?? []), ...(input.filters ?? []), ...input.values!.map((value) => value.field)], fields);
    const cache = collection(workbook(), "PivotCaches").Create(1, source);
    const pivot = cache.CreatePivotTable(rangeOf(sheet, input.destination!), input.name);
    addFields(pivot, input);
    return { operation: "create", sheet: String(sheet.Name), name: input.name, range: addressOf(pivot.TableRange1) };
  }
  if (!existing) throw new ToolFailure("invalid_arguments", `pivot table '${input.name}' not found; list them with get_objects`);
  const { pivot } = existing;
  if (input.operation === "delete") {
    pivot.TableRange2.Clear();
    return { operation: "delete", name: input.name };
  }
  assertFields([...(input.rows ?? []), ...(input.columns ?? []), ...(input.filters ?? []), ...(input.values ?? []).map((value) => value.field)], itemsOf(pivot, "PivotFields").map((field) => String(field.Name)));
  const groups: Array<[string, unknown]> = [["RowFields", input.rows], ["ColumnFields", input.columns], ["PageFields", input.filters], ["DataFields", input.values]];
  for (const [group, wanted] of groups) {
    if (wanted === undefined) continue;
    for (const field of itemsOf(pivot, group)) field.Orientation = HIDDEN; // a collection shrinks as it is emptied, so the items were listed first
  }
  addFields(pivot, input);
  if (input.newName) pivot.Name = input.newName;
  return { operation: "update", name: input.newName ?? input.name };
}
