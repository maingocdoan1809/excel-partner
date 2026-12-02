import type { FormatRangeInput } from "../../../../protocol/src/index.js";
import type { WpsObject } from "../api.js";
import { XL, addressOf, rangeOf, sheetOf, toColor } from "./model.js";

const HORIZONTAL = { Left: XL.left, Center: XL.center, Right: XL.right, Justify: XL.justify, General: XL.general } as const;
const VERTICAL = { Top: XL.top, Center: XL.center, Bottom: XL.bottom } as const;

/** The settings applied to every cell, in the order they are reported. */
const CELL_SETTINGS = ["bold", "italic", "underline", "fontSize", "fontColor", "fillColor", "numberFormat", "horizontalAlignment", "verticalAlignment", "wrapText"] as const;

const OUTER_EDGES = [XL.edgeTop, XL.edgeBottom, XL.edgeLeft, XL.edgeRight];

/**
 * Office.js measures a column in pixels at 96 dpi and WPS in characters of the default font. Excel's own conversion
 * between the two (7 pixels a character, 5 for the padding) keeps the widths the model asks for.
 */
export const pixelsToCharacters = (pixels: number): number => Math.max(0, (pixels - 5) / 7);

function applyBorders(range: WpsObject, mode: "all" | "outline" | "none"): void {
  if (mode === "none") { range.Borders.LineStyle = XL.clearNone; return; }
  const edges: number[] = [...OUTER_EDGES];
  if (mode === "all") {
    // Inside borders only exist for ranges with more than one row/column.
    if (range.Rows.Count > 1) edges.push(XL.insideHorizontal);
    if (range.Columns.Count > 1) edges.push(XL.insideVertical);
  }
  for (const edge of edges) {
    const border = range.Borders.Item(edge);
    border.LineStyle = XL.continuous;
    border.Weight = XL.thin;
    border.Color = 0;
  }
}

export async function formatRange(input: FormatRangeInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const range = rangeOf(sheet, input.address);
  const f = input.format;

  if (f.bold !== undefined) range.Font.Bold = f.bold;
  if (f.italic !== undefined) range.Font.Italic = f.italic;
  if (f.underline !== undefined) range.Font.Underline = f.underline ? XL.underlineSingle : XL.clearNone;
  if (f.fontSize !== undefined) range.Font.Size = f.fontSize;
  if (f.fontColor !== undefined) range.Font.Color = toColor(f.fontColor);
  if (f.fillColor !== undefined) range.Interior.Color = toColor(f.fillColor);
  if (f.numberFormat !== undefined) range.NumberFormat = f.numberFormat;
  if (f.horizontalAlignment !== undefined) range.HorizontalAlignment = HORIZONTAL[f.horizontalAlignment];
  if (f.verticalAlignment !== undefined) range.VerticalAlignment = VERTICAL[f.verticalAlignment];
  if (f.wrapText !== undefined) range.WrapText = f.wrapText;
  const applied: string[] = CELL_SETTINGS.filter((name) => f[name] !== undefined);

  if (f.columnWidth !== undefined) { range.EntireColumn.ColumnWidth = pixelsToCharacters(f.columnWidth); applied.push("columnWidth"); }
  if (f.rowHeight !== undefined) { range.EntireRow.RowHeight = f.rowHeight; applied.push("rowHeight"); }
  if (f.borders !== undefined) { applyBorders(range, f.borders); applied.push("borders"); }
  if (f.autofitColumns) { range.Columns.AutoFit(); applied.push("autofitColumns"); }

  return { sheet: String(sheet.Name), address: addressOf(range), applied };
}
