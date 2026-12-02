import type { ManageNamesInput, PageLayoutInput, ResizeRangeInput, SheetViewInput, Size } from "../../../../protocol/src/index.js";
import { ToolFailure } from "../../executor/common.js";
import { attempt, wpsApp, type WpsObject } from "../api.js";
import { pixelsToCharacters } from "./format.js";
import { addressOf, rangeOf, sheetOf, workbook } from "./model.js";

/** Office.js sizes columns and rows in points; WPS takes characters for a column and points for a row. */
export function applySize(range: WpsObject, size: Size, axis: "width" | "height"): void {
  const sheet = range.Worksheet;
  if (axis === "width") {
    const columns = range.EntireColumn;
    if (size.type === "points") columns.ColumnWidth = pixelsToCharacters(size.value! * 96 / 72);
    else if (size.type === "standard") columns.ColumnWidth = sheet.StandardWidth;
    else columns.AutoFit();
  } else {
    const rows = range.EntireRow;
    if (size.type === "points") rows.RowHeight = size.value!;
    else if (size.type === "standard") rows.RowHeight = sheet.StandardHeight;
    else rows.AutoFit();
  }
}

export async function resizeRange(input: ResizeRangeInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const range = input.address ? rangeOf(sheet, input.address) : sheet.Cells;
  if (input.width) applySize(range, input.width, "width");
  if (input.height) applySize(range, input.height, "height");
  return { sheet: String(sheet.Name), address: input.address ? addressOf(range) : "entire sheet", width: input.width ?? null, height: input.height ?? null };
}

const VIEWS = { normal: 1, pageBreakPreview: 2, pageLayout: 3 } as const;

/** Run `work` with the sheet in the window, then bring back the sheet the person was on. */
function onSheet<T>(sheet: WpsObject, work: () => T): T {
  const app = wpsApp();
  const before = app.ActiveSheet;
  if (before.Name === sheet.Name) return work();
  sheet.Activate();
  try { return work(); } finally { before.Activate(); }
}

export async function sheetView(input: SheetViewInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const active = wpsApp().ActiveSheet;
  const applied: string[] = [];
  if ((input.view !== undefined || input.zoomPercent !== undefined) && active.Name !== sheet.Name) {
    throw new ToolFailure("invalid_arguments", `view and zoomPercent apply to the active sheet ('${active.Name}'); activate '${sheet.Name}' first with manage_sheet`);
  }
  const window = wpsApp().ActiveWindow;
  if (input.view !== undefined) { window.View = VIEWS[input.view]; applied.push("view"); }
  if (input.zoomPercent !== undefined) { window.Zoom = input.zoomPercent; applied.push("zoomPercent"); }
  if (input.showGridlines !== undefined || input.showHeadings !== undefined) {
    onSheet(sheet, () => {
      if (input.showGridlines !== undefined) { wpsApp().ActiveWindow.DisplayGridlines = input.showGridlines; applied.push("showGridlines"); }
      if (input.showHeadings !== undefined) { wpsApp().ActiveWindow.DisplayHeadings = input.showHeadings; applied.push("showHeadings"); }
    });
  }
  return { sheet: String(sheet.Name), applied };
}

/** A name WPS reports as `Sheet1!Total` belongs to that sheet; a plain one belongs to the workbook. */
function splitName(full: string): { scope: string; name: string } {
  const bang = full.lastIndexOf("!");
  if (bang === -1) return { scope: "workbook", name: full };
  const raw = full.slice(0, bang);
  return { scope: raw.startsWith("'") && raw.endsWith("'") ? raw.slice(1, -1).replace(/''/g, "'") : raw, name: full.slice(bang + 1) };
}

function allNames(): Array<{ item: WpsObject; scope: string; name: string }> {
  const names = workbook().Names;
  const found: Array<{ item: WpsObject; scope: string; name: string }> = [];
  for (let i = 1; i <= names.Count; i++) {
    const item = names.Item(i);
    found.push({ item, ...splitName(String(item.Name)) });
  }
  return found;
}

export async function manageNames(input: ManageNamesInput): Promise<unknown> {
  const existing = allNames();
  if (input.operation === "list") {
    return {
      names: existing.filter((entry) => attempt(() => entry.item.Visible !== false, true)).map((entry) => ({
        name: entry.name, reference: String(entry.item.RefersTo), scope: entry.scope, comment: attempt(() => String(entry.item.Comment ?? "") || null, null),
      })),
    };
  }
  const match = existing.find((entry) => entry.name === input.name && entry.scope === input.scope);
  if (input.operation === "delete") {
    if (!match) throw new ToolFailure("invalid_arguments", `no name '${input.name}' at ${input.scope} scope`);
    match.item.Delete();
    return { operation: "delete", name: input.name, scope: input.scope };
  }
  if (match) throw new ToolFailure("invalid_arguments", `name '${input.name}' already exists at ${input.scope} scope; delete it first`);
  const reference = input.reference!.startsWith("=") ? input.reference! : `=${input.reference!}`;
  const names = input.scope === "workbook" ? workbook().Names : sheetOf({ name: input.scope }).Names;
  const added = names.Add(input.name, reference);
  if (input.comment) attempt(() => { added.Comment = input.comment; }, undefined);
  return { operation: "add", name: input.name, reference, scope: input.scope };
}

const PAPER = { Letter: 1, Tabloid: 3, Legal: 5, A3: 8, A4: 9, A5: 11 } as const;
const absolute = (address: string): string => address.replace(/\$/g, "").split(":").map((part) => part.replace(/^([A-Za-z]*)(\d*)$/, (_, column: string, row: string) => `${column ? `$${column.toUpperCase()}` : ""}${row ? `$${row}` : ""}`)).join(":");

export async function pageLayout(input: PageLayoutInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const setup = sheet.PageSetup;
  const applied: string[] = [];
  const did = (name: string, run: () => void) => { run(); applied.push(name); };

  if (input.printArea) did("printArea", () => { setup.PrintArea = absolute(input.printArea!); });
  if (input.orientation) did("orientation", () => { setup.Orientation = input.orientation === "landscape" ? 2 : 1; });
  if (input.paperSize) did("paperSize", () => { setup.PaperSize = PAPER[input.paperSize!]; });
  if (input.scalePercent !== undefined) did("scalePercent", () => { setup.Zoom = input.scalePercent; });
  else if (input.fitToPagesWide !== undefined || input.fitToPagesTall !== undefined) {
    did("fitToPages", () => { setup.Zoom = false; setup.FitToPagesWide = input.fitToPagesWide ?? 1; setup.FitToPagesTall = input.fitToPagesTall || false; });
  }
  if (input.repeatTitleRows) did("repeatTitleRows", () => { setup.PrintTitleRows = absolute(input.repeatTitleRows!); });
  if (input.repeatTitleColumns) did("repeatTitleColumns", () => { setup.PrintTitleColumns = absolute(input.repeatTitleColumns!); });
  const m = input.marginsInches;
  if (m) {
    did("margins", () => {
      if (m.left !== undefined) setup.LeftMargin = m.left * 72;
      if (m.right !== undefined) setup.RightMargin = m.right * 72;
      if (m.top !== undefined) setup.TopMargin = m.top * 72;
      if (m.bottom !== undefined) setup.BottomMargin = m.bottom * 72;
    });
  }
  if (input.header) did("header", () => {
    if (input.header!.left !== undefined) setup.LeftHeader = input.header!.left;
    if (input.header!.center !== undefined) setup.CenterHeader = input.header!.center;
    if (input.header!.right !== undefined) setup.RightHeader = input.header!.right;
  });
  if (input.footer) did("footer", () => {
    if (input.footer!.left !== undefined) setup.LeftFooter = input.footer!.left;
    if (input.footer!.center !== undefined) setup.CenterFooter = input.footer!.center;
    if (input.footer!.right !== undefined) setup.RightFooter = input.footer!.right;
  });
  if (input.centerHorizontally !== undefined) did("centerHorizontally", () => { setup.CenterHorizontally = input.centerHorizontally; });
  if (input.centerVertically !== undefined) did("centerVertically", () => { setup.CenterVertically = input.centerVertically; });
  if (input.printGridlines !== undefined) did("printGridlines", () => { setup.PrintGridlines = input.printGridlines; });
  if (input.printHeadings !== undefined) did("printHeadings", () => { setup.PrintHeadings = input.printHeadings; });
  if (input.clearPageBreaks) did("clearPageBreaks", () => { sheet.ResetAllPageBreaks(); });
  // A break goes before the given cell; a column A / row 1 anchor keeps each break to one direction.
  if (input.rowBreaks?.length) did("rowBreaks", () => input.rowBreaks!.forEach((row) => sheet.HPageBreaks.Add(sheet.Range(`A${row}`))));
  if (input.columnBreaks?.length) did("columnBreaks", () => input.columnBreaks!.forEach((column) => sheet.VPageBreaks.Add(sheet.Range(`${column.toUpperCase()}1`))));
  return { sheet: String(sheet.Name), applied };
}
