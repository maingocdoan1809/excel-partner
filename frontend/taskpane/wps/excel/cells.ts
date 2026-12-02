import { parseCell, type BorderSide, type CellStyle, type SetCellsInput } from "../../../../protocol/src/index.js";
import { ToolFailure } from "../../executor/common.js";
import { wpsApp, type WpsObject } from "../api.js";
import { applySize } from "./layout.js";
import { XL, geometryOf, rangeOf, sheetOf, toColor, withoutRecalculation } from "./model.js";
import { assertCanWrite } from "./write.js";

const HORIZONTAL = { Left: XL.left, Center: XL.center, Right: XL.right, General: XL.general } as const;
const LINE_STYLE = { solid: 1, dashed: -4115, dotted: -4118, double: -4119 } as const;
const LINE_WEIGHT = { thin: 2, medium: -4138, thick: 4 } as const;
const SIDES = { top: XL.edgeTop, bottom: XL.edgeBottom, left: XL.edgeLeft, right: XL.edgeRight } as const;

function applyStyle(cell: WpsObject, style: CellStyle): void {
  if (style.fontColor) cell.Font.Color = toColor(style.fontColor);
  if (style.fontSize !== undefined) cell.Font.Size = style.fontSize;
  if (style.fontFamily) cell.Font.Name = style.fontFamily;
  if (style.bold !== undefined) cell.Font.Bold = style.bold;
  if (style.italic !== undefined) cell.Font.Italic = style.italic;
  if (style.underline !== undefined) cell.Font.Underline = style.underline ? XL.underlineSingle : XL.clearNone;
  if (style.strikethrough !== undefined) cell.Font.Strikethrough = style.strikethrough;
  if (style.backgroundColor) cell.Interior.Color = toColor(style.backgroundColor);
  if (style.horizontalAlignment) cell.HorizontalAlignment = HORIZONTAL[style.horizontalAlignment];
  if (style.wrapText !== undefined) cell.WrapText = style.wrapText;
  if (style.numberFormat) cell.NumberFormat = style.numberFormat;
}

function applyEdge(cell: WpsObject, edge: number, side: BorderSide): void {
  const border = cell.Borders.Item(edge);
  border.LineStyle = LINE_STYLE[side.style];
  border.Weight = LINE_WEIGHT[side.weight];
  border.Color = toColor(side.color);
}

function applyBorders(cell: WpsObject, borders: NonNullable<SetCellsInput["cells"][string]["borders"]>): void {
  if (borders.all) for (const edge of Object.values(SIDES)) applyEdge(cell, edge, borders.all);
  for (const [side, edge] of Object.entries(SIDES) as Array<[keyof typeof SIDES, number]>) if (borders[side]) applyEdge(cell, edge, borders[side]!);
}

const MANY_CELLS = 200;

export async function setCells(input: SetCellsInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const entries = Object.entries(input.cells).map(([address, spec]) => {
    const cleaned = address.replace(/\$/g, "");
    const position = parseCell(cleaned);
    if (!position) throw new ToolFailure("invalid_arguments", `'${address}' is not a single cell`);
    return { address: cleaned, spec, position };
  });

  const bounds = entries.reduce((b, e) => ({
    r0: Math.min(b.r0, e.position.row), c0: Math.min(b.c0, e.position.col), r1: Math.max(b.r1, e.position.row), c1: Math.max(b.c1, e.position.col),
  }), { r0: Infinity, c0: Infinity, r1: -1, c1: -1 });
  const source = rangeOf(sheet, `${sheet.Cells.Item(bounds.r0, bounds.c0).Address(false, false)}:${sheet.Cells.Item(bounds.r1, bounds.c1).Address(false, false)}`);

  // Everything that can be refused is checked before the first change.
  if (!input.allowOverwrite) {
    for (const entry of entries) {
      if (entry.spec.value === undefined && entry.spec.formula === undefined) continue;
      const cell = sheet.Range(entry.address);
      assertCanWrite(cell, geometryOf(cell), false);
    }
    if (input.copyTo) {
      const destination = rangeOf(sheet, input.copyTo);
      const inSource = (row: number, column: number) => row + 1 >= bounds.r0 && row + 1 <= bounds.r1 && column + 1 >= bounds.c0 && column + 1 <= bounds.c1;
      assertCanWrite(destination, geometryOf(destination), false, inSource);
    }
  }

  const formulaCells: string[] = [];
  const write = () => {
    for (const { address, spec } of entries) {
      const cell = sheet.Range(address);
      if (spec.formula !== undefined) {
        cell.Formula = spec.formula.startsWith("=") ? spec.formula : `=${spec.formula}`;
        formulaCells.push(address);
      } else if (spec.value !== undefined) {
        cell.Value2 = spec.value;
      }
      if (spec.style) applyStyle(cell, spec.style);
      if (spec.borders) applyBorders(cell, spec.borders);
      if (spec.note !== undefined) {
        try { cell.ClearComments(); } catch { /* no note yet */ }
        cell.AddComment(spec.note);
      }
    }
    if (input.copyTo) source.Copy(rangeOf(sheet, input.copyTo));
  };
  try {
    if (entries.length > MANY_CELLS) withoutRecalculation(write); else write();
  } finally {
    wpsApp().CutCopyMode = false;
  }
  if (input.resizeWidth) applySize(source, input.resizeWidth, "width");
  if (input.resizeHeight) applySize(source, input.resizeHeight, "height");

  // What the formulas evaluated to, so a #REF! or #NAME? is seen straight away.
  const formulaResults: Record<string, number | string> = {};
  const errors: string[] = [];
  for (const address of formulaCells.slice(0, 200)) {
    const cell = sheet.Range(address);
    const text = String(cell.Text ?? "");
    const value = cell.Value2;
    if (text.startsWith("#")) { formulaResults[address] = text; errors.push(`${address}=${text}`); }
    else if (value !== null && value !== undefined && value !== "") formulaResults[address] = value as number | string;
  }
  const messages = errors.length ? [`${errors.length} formula(s) evaluated to an error: ${errors.slice(0, 5).join(", ")}`] : [];
  return {
    sheet: String(sheet.Name), cellsWritten: entries.length, ...(input.copyTo ? { copiedTo: input.copyTo } : {}), formulaResults,
    ...(messages.length > 0 ? { messages } : {}),
  };
}
