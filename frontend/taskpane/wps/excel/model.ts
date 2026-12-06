import { EXECUTOR_CAPS, type CellValue, type SheetRef } from "../../../../protocol/src/index.js";
import type { ScanChunk } from "../../executor/audit.js";
import { ToolFailure } from "../../executor/common.js";
import type { Geometry } from "../../executor/write.js";
import { wpsApp, wpsPaneDocument, type WpsObject } from "../api.js";

export { fromColor, toColor } from "../color.js";

export type { Geometry };

/** The VBA constants WPS Spreadsheets shares with Excel (it does not export them to the page). */
export const XL = {
  shiftDown: -4121, shiftToRight: -4161, shiftUp: -4162, shiftToLeft: -4159,
  cellFormulas: -4123, cellConstants: 2, cellVisible: 12, errors: 16,
  pasteValues: -4163, pasteFormulas: -4123, pasteFormats: -4122,
  clearNone: -4142,
  left: -4131, center: -4108, right: -4152, justify: -4130, general: 1, top: -4160, bottom: -4107,
  edgeLeft: 7, edgeTop: 8, edgeBottom: 9, edgeRight: 10, insideVertical: 11, insideHorizontal: 12,
  continuous: 1, thin: 2, underlineSingle: 2,
  filterValues: 7, filterAnd: 1, filterOr: 2, topItems: 3, bottomItems: 4, topPercent: 5, bottomPercent: 6,
  calculationManual: -4135,
  visible: -1, hidden: 0, veryHidden: 2,
} as const;

export const workbook = (): WpsObject => wpsPaneDocument.document("excel");

export function activeSheetOfWorkbook(): WpsObject {
  return wpsPaneDocument.isActive("excel") ? wpsApp().ActiveSheet : workbook().ActiveSheet;
}

export function worksheets(): WpsObject[] {
  const all = workbook().Worksheets;
  const list: WpsObject[] = [];
  for (let i = 1; i <= all.Count; i++) list.push(all.Item(i));
  return list;
}

/** Some WPS collections are properties and some are methods (`Range.Address` is one): take either. */
export function collection(owner: WpsObject, name: string): WpsObject {
  const value = owner[name];
  return typeof value === "function" ? value.call(owner) : value;
}

/** The items of a collection of `owner` (`ChartObjects`, `Shapes`, `ListObjects`, ...), 1-based as WPS counts them. */
export function itemsOf(owner: WpsObject, name: string): WpsObject[] {
  const items = collection(owner, name);
  const list: WpsObject[] = [];
  for (let i = 1; i <= Number(items?.Count ?? 0); i++) list.push(items.Item(i));
  return list;
}

/** WPS gives sheets no stable id: the position stands in for it, so an id is only good until the sheets are moved. */
export const sheetId = (sheet: WpsObject): string => String(sheet.Index);

export function visibilityOf(sheet: WpsObject): "Visible" | "Hidden" | "VeryHidden" {
  return sheet.Visible === XL.visible ? "Visible" : sheet.Visible === XL.veryHidden ? "VeryHidden" : "Hidden";
}

export function findSheet(name: string): WpsObject | null {
  try { return workbook().Worksheets.Item(name) ?? null; } catch { return null; }
}

/** The sheet a tool names (by name, or by the id `get_sheets` reported), else the open one. */
export function sheetOf(ref?: SheetRef): WpsObject {
  if (ref?.name) {
    const sheet = findSheet(ref.name);
    if (!sheet) throw new ToolFailure("sheet_not_found", `there is no sheet named '${ref.name}'`);
    return sheet;
  }
  if (ref?.id) {
    // The id is the sheet's position (see sheetId), so it is looked up directly instead of asking every sheet.
    const sheet = Number.isInteger(Number(ref.id)) ? workbook().Worksheets.Item(Number(ref.id)) : null;
    if (!sheet || sheetId(sheet) !== ref.id) throw new ToolFailure("sheet_not_found", `there is no sheet with id '${ref.id}'`);
    return sheet;
  }
  return activeSheetOfWorkbook();
}

export function rangeOf(sheet: WpsObject, address: string): WpsObject {
  try {
    const range = sheet.Range(address);
    if (!range) throw new Error("no range");
    void range.Row;
    return range;
  } catch {
    throw new ToolFailure("range_not_found", `'${address}' is not a valid range on sheet '${sheet.Name}'`);
  }
}

/** The address as Excel reports it for these tools: no sheet name, no dollar signs. */
export const addressOf = (range: WpsObject): string => String(range.Address(false, false));

export function geometryOf(range: WpsObject): Geometry {
  return { rowIndex: range.Row - 1, columnIndex: range.Column - 1, rowCount: range.Rows.Count, columnCount: range.Columns.Count };
}

/** `rows` x `columns` cells starting at a zero-based offset inside `base`. */
export function blockOf(sheet: WpsObject, base: Geometry, rowOffset: number, rows: number, columns = base.columnCount, columnOffset = 0): WpsObject {
  const first = sheet.Cells.Item(base.rowIndex + rowOffset + 1, base.columnIndex + columnOffset + 1);
  const last = sheet.Cells.Item(base.rowIndex + rowOffset + rows, base.columnIndex + columnOffset + columns);
  return sheet.Range(first, last);
}

/** WPS returns a lone value for one cell and a 2-D array for several. */
export function toGrid<T>(value: unknown): T[][] {
  return Array.isArray(value) ? (value as T[][]) : [[value as T]];
}

/** The text of cells that hold an error: WPS reads their value as null and keeps `#DIV/0!` in `Text`. */
export function errorCells(range: WpsObject, cap = 500): Array<{ row: number; column: number; text: string }> {
  const found: Array<{ row: number; column: number; text: string }> = [];
  for (const kind of [XL.cellFormulas, XL.cellConstants]) {
    let hit: WpsObject;
    try { hit = range.SpecialCells(kind, XL.errors); } catch { hit = null; }
    if (!hit) continue;
    for (let a = 1; a <= hit.Areas.Count && found.length < cap; a++) {
      const area = hit.Areas.Item(a);
      for (let i = 1; i <= area.Cells.Count && found.length < cap; i++) {
        const cell = area.Cells.Item(i);
        found.push({ row: cell.Row, column: cell.Column, text: String(cell.Text) });
      }
    }
  }
  return found;
}

/**
 * The values of a range as the tools report them: empty cells are "", cells holding an error show it (`#N/A`). An error reads as
 * null like an empty cell, so the search for them runs only when the grid has such a cell, and not at all when `errors` is false
 * (a caller that skips error text anyway).
 */
export function readValues(range: WpsObject, errors = true): CellValue[][] {
  let hasNull = false;
  const grid = toGrid<CellValue | undefined>(range.Value2).map((row) => row.map((value): CellValue => {
    if (value !== null && value !== undefined) return value;
    hasNull = true;
    return "";
  }));
  if (errors && hasNull) {
    for (const cell of errorCells(range)) {
      const row = grid[cell.row - range.Row];
      if (row) row[cell.column - range.Column] = cell.text;
    }
  }
  return grid;
}

export function readFormulas(range: WpsObject): string[][] {
  return toGrid<unknown>(range.Formula).map((row) => row.map((formula) => (formula === null || formula === undefined ? "" : String(formula))));
}

/**
 * The text of every cell as displayed. WPS reads `Text` of one cell at a time (it is null for several), so a cell whose value
 * is already known to be empty (`values`, read from the same range) is not asked: nothing displays there.
 */
export function readText(range: WpsObject, values: CellValue[][]): string[][] {
  const cells = range.Cells;
  return values.map((row, r) => row.map((value, c) => (value === "" ? "" : String(cells.Item(r + 1, c + 1).Text ?? ""))));
}

/** The part of a sheet that holds something, or null for an empty sheet. */
export function usedRangeOf(sheet: WpsObject): WpsObject | null {
  const used = sheet.UsedRange;
  if (!used) return null;
  if (used.Cells.Count === 1 && String(used.Formula ?? "") === "") return null;
  return used;
}

/** Whole rows that fit one read or write: the executor's cell cap spread over the width. */
export const rowsPerChunk = (columns: number): number => Math.max(1, Math.floor(EXECUTOR_CAPS.readCells / Math.max(1, columns)));

/**
 * Visit the used range of one sheet (or every visible sheet) in bounded row chunks, optionally limited to `address`, up to the
 * executor's scan cap. `visit` returns true to stop early. Formulas are read only when `formulas` is true. Errors in the values
 * are left out unless `errors` is true.
 */
export function scanCells(
  target: { sheet?: SheetRef; address?: string },
  options: { formulas?: boolean; errors?: boolean },
  visit: (chunk: ScanChunk) => boolean | void,
): { scanTruncated: boolean; sheetsScanned: number } {
  const sheets = target.sheet ? [sheetOf(target.sheet)] : worksheets().filter((sheet) => visibilityOf(sheet) === "Visible");
  let scanned = 0, sheetsScanned = 0;
  for (const sheet of sheets) {
    let area = usedRangeOf(sheet);
    if (area && target.address) {
      try { area = wpsApp().Intersect(area, rangeOf(sheet, target.address)) ?? null; } catch { area = null; }
    }
    if (!area) continue;
    sheetsScanned++;
    const g = geometryOf(area);
    const perChunk = rowsPerChunk(g.columnCount);
    for (let offset = 0; offset < g.rowCount; offset += perChunk) {
      if (scanned >= EXECUTOR_CAPS.searchScanCells) return { scanTruncated: true, sheetsScanned };
      const rows = Math.min(perChunk, g.rowCount - offset);
      const block = blockOf(sheet, g, offset, rows);
      scanned += rows * g.columnCount;
      const chunk: ScanChunk = {
        sheet: String(sheet.Name), rowIndex: g.rowIndex + offset, columnIndex: g.columnIndex, rows, columns: g.columnCount,
        values: readValues(block, options.errors === true), formulas: options.formulas ? readFormulas(block) : [],
      };
      if (visit(chunk) === true) return { scanTruncated: false, sheetsScanned };
    }
  }
  return { scanTruncated: false, sheetsScanned };
}

/** Run a change with calculation and redrawing paused, so many small edits are not each followed by a recalculation. */
export function withoutRecalculation<T>(work: () => T): T {
  const app = wpsApp();
  const calculation = app.Calculation, redraw = app.ScreenUpdating;
  app.ScreenUpdating = false;
  app.Calculation = XL.calculationManual;
  try { return work(); } finally { app.Calculation = calculation; app.ScreenUpdating = redraw; }
}

/** Run a change with WPS's alerts off, so a delete or a merge never waits for someone to click. */
export function quietly<T>(work: () => T): T {
  const app = wpsApp();
  const before = app.DisplayAlerts;
  app.DisplayAlerts = false;
  try { return work(); } finally { app.DisplayAlerts = before; }
}
