import {
  EXECUTOR_CAPS,
  type CellValue,
  type ReadRangeInput,
  type SearchDataInput,
} from "../../../../protocol/src/index.js";
import { cellAddress } from "../../executor/audit.js";
import { normalizeValues, toCsv, truncateCells } from "../../executor/common.js";
import { OBJECT_SELECTED_NOTE, buildMatcher } from "../../executor/read.js";
import { wpsApp, type WpsObject } from "../api.js";
import {
  activeSheetOfWorkbook, addressOf, blockOf, geometryOf, rangeOf, readFormulas, readText, readValues, rowsPerChunk, scanCells, sheetId, sheetOf, toGrid, usedRangeOf, visibilityOf, workbook, worksheets,
  type Geometry,
} from "./model.js";

/** WPS gives a range for a cell selection; anything else (a shape, a chart) has no `Address` method. */
const selectionRange = (): WpsObject | null => {
  const selection = wpsApp().Selection;
  return selection && typeof selection.Address === "function" ? selection : null;
};

export async function getSelectionLabel(): Promise<{ label: string; title: string }> {
  const range = selectionRange();
  if (!range) return { label: "Selected object", title: "A shape, chart or other object is selected" };
  const cells = range.Rows.Count * range.Columns.Count;
  const address = addressOf(range);
  return { label: cells > 1 ? `${address} · ${cells} cells` : address, title: "Current selection (sent with your message)" };
}

/** Column headers for the selected columns: the table the selection touches, else the first row of the used range above it. */
function detectHeaders(sheet: WpsObject, selection: WpsObject, g: Geometry): string[] | null {
  let headerRow: number | null = null;
  const tables = sheet.ListObjects;
  const count = tables.Count;
  for (let i = 1; i <= count && headerRow === null; i++) {
    const table = tables.Item(i);
    try { if (wpsApp().Intersect(table.Range, selection)) headerRow = table.HeaderRowRange.Row - 1; } catch { /* no header row to name */ }
  }
  if (headerRow === null) {
    const used = usedRangeOf(sheet);
    if (used) headerRow = used.Row - 1;
  }
  if (headerRow === null || g.rowIndex <= headerRow) return null;
  const header = toGrid<unknown>(sheet.Range(sheet.Cells.Item(headerRow + 1, g.columnIndex + 1), sheet.Cells.Item(headerRow + 1, g.columnIndex + g.columnCount)).Value2)[0] ?? [];
  const cells = header.map((value) => (value === null || value === undefined ? "" : String(value)));
  return cells.some((cell) => cell !== "") ? cells : null;
}

export async function getSelection(): Promise<unknown> {
  const sheet = wpsApp().ActiveSheet;
  const book = workbook();
  const base = { workbookName: String(book.Name), workbookUrl: String(book.FullName ?? ""), sheet: String(sheet.Name), sheetId: sheetId(sheet) };
  const range = selectionRange();
  if (!range) {
    return { ...base, address: "", rowCount: 0, columnCount: 0, values: [], headers: null, truncated: false, note: OBJECT_SELECTED_NOTE };
  }
  const g = geometryOf(range);
  const truncated = g.rowCount * g.columnCount > EXECUTOR_CAPS.selectionCells;
  const rows = truncated ? Math.max(1, Math.floor(EXECUTOR_CAPS.selectionCells / g.columnCount)) : g.rowCount;
  const values = normalizeValues(readValues(truncated ? blockOf(sheet, g, 0, rows) : range));
  return {
    ...base,
    address: addressOf(range),
    rowCount: g.rowCount,
    columnCount: g.columnCount,
    values: truncated ? truncateCells(values, EXECUTOR_CAPS.selectionCells) : values,
    headers: detectHeaders(sheet, range, g),
    truncated,
  };
}

export async function getSheets(): Promise<unknown> {
  const active = String(activeSheetOfWorkbook()?.Name ?? "");
  return {
    activeSheet: active,
    sheets: worksheets().map((sheet) => {
      const name = String(sheet.Name);
      const used = usedRangeOf(sheet);
      const lists = sheet.ListObjects;
      const tables = [];
      for (let i = 1, count = lists.Count; i <= count; i++) {
        const table = lists.Item(i);
        tables.push({ name: String(table.Name), range: addressOf(table.Range) });
      }
      return { id: sheetId(sheet), name, visibility: visibilityOf(sheet), usedRange: used ? addressOf(used) : null, isActive: name === active, tables };
    }),
  };
}

export async function readRange(input: ReadRangeInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const full = rangeOf(sheet, input.address);
  const g = geometryOf(full);
  const cap = rowsPerChunk(g.columnCount);
  const rows = Math.max(0, Math.min(input.maxRows ?? cap, cap, g.rowCount - input.offset));
  const page = rows === 0 ? null : blockOf(sheet, g, input.offset, rows);
  const values = page ? readValues(page) : [];
  const end = input.offset + rows;
  const hasMore = end < g.rowCount;
  const base = {
    sheet: String(sheet.Name),
    address: addressOf(full),
    rowCount: g.rowCount,
    columnCount: g.columnCount,
    offset: input.offset,
    returnedRows: rows,
    hasMore,
    nextOffset: hasMore ? end : null,
    truncated: hasMore,
  };
  const formulas = input.includeFormulas ? (page ? readFormulas(page) : []) : null;
  const extra = input.includeText ? { text: page ? readText(page, values) : [] } : {};
  return input.format === "csv" ? { ...base, csv: toCsv(values), formulas, ...extra } : { ...base, values, formulas, ...extra };
}

interface Match { sheet: string; address: string; value: CellValue; formula?: string }

export async function searchData(input: SearchDataInput): Promise<unknown> {
  const isMatch = buildMatcher(input);
  const wanted = input.offset + input.limit + 1; // one extra tells us whether more exist
  const matches: Match[] = [];

  const { scanTruncated } = scanCells(input, { formulas: input.matchFormulas, errors: true }, (chunk) => {
    for (let r = 0; r < chunk.rows; r++) {
      for (let c = 0; c < chunk.columns; c++) {
        const value = chunk.values[r]?.[c];
        const formula = input.matchFormulas ? String(chunk.formulas[r]?.[c] ?? "") : "";
        const isFormula = formula.startsWith("=");
        if (!isFormula && (value === null || value === undefined || value === "")) continue;
        if (!isMatch(isFormula ? formula : String(value))) continue;
        matches.push({ sheet: chunk.sheet, address: cellAddress(chunk.rowIndex + r, chunk.columnIndex + c), value: value as CellValue, ...(isFormula ? { formula } : {}) });
        if (matches.length >= wanted) return true;
      }
    }
    return false;
  });

  const page = matches.slice(input.offset, input.offset + input.limit);
  const hasMore = matches.length > input.offset + input.limit;
  return { matches: page, totalFound: matches.length, returned: page.length, hasMore, nextOffset: hasMore ? input.offset + input.limit : null, scanTruncated };
}
