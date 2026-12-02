import {
  EXECUTOR_CAPS,
  parseCell,
  type CellValue,
  type ClearRangeInput,
  type CopyToInput,
  type SetFormulaInput,
  type WriteRangeInput,
} from "../../../../protocol/src/index.js";
import { cellAddress } from "../../executor/audit.js";
import { ToolFailure, isFormulaString } from "../../executor/common.js";
import { overwriteFailure, summariseFormulas, type Occupancy } from "../../executor/write.js";
import { wpsApp, type WpsObject } from "../api.js";
import { XL, addressOf, blockOf, geometryOf, rangeOf, readFormulas, readValues, sheetOf, type Geometry } from "./model.js";

/** Non-empty cells (constants, or formulas even when they evaluate to "") of a range; formatting alone does not count. */
function occupied(range: WpsObject, g: Geometry, skip?: (row: number, column: number) => boolean): Occupancy {
  const found: Occupancy = { total: 0, cells: [] };
  readFormulas(range).forEach((row, r) => row.forEach((cell, c) => {
    if (cell === "") return;
    const absRow = g.rowIndex + r, absColumn = g.columnIndex + c;
    if (skip?.(absRow, absColumn)) return;
    found.total++;
    if (found.cells.length < EXECUTOR_CAPS.overwritePreview) found.cells.push(cellAddress(absRow, absColumn));
  }));
  return found;
}

export function assertCanWrite(range: WpsObject, g: Geometry, allowOverwrite: boolean, skip?: (row: number, column: number) => boolean): void {
  if (allowOverwrite) return;
  const found = occupied(range, g, skip);
  if (found.total > 0) throw overwriteFailure(found);
}

/** What the formulas of a just-written block evaluated to (errors show as `#REF!`, as in `readValues`). */
export function reportFormulaResults(sheet: WpsObject, g: Geometry, extraMessages: string[] = []) {
  return summariseFormulas(g, extraMessages, (rows) => {
    const block = blockOf(sheet, g, 0, rows);
    return { formulas: readFormulas(block), values: readValues(block) };
  });
}

/**
 * Write a grid in one assignment. `null` means "leave this cell alone", which WPS has no way to say inside one assignment (it
 * would empty the cell), so a grid with such holes is written run by run.
 */
function assignGrid(sheet: WpsObject, target: WpsObject, g: Geometry, grid: Array<Array<CellValue | null>>): void {
  if (grid.every((row) => row.every((cell) => cell !== null))) {
    target.Value2 = grid;
    return;
  }
  grid.forEach((row, r) => {
    let c = 0;
    while (c < row.length) {
      if (row[c] === null) { c++; continue; }
      let end = c;
      while (end < row.length && row[end] !== null) end++;
      blockOf(sheet, g, r, 1, end - c, c).Value2 = [row.slice(c, end)];
      c = end;
    }
  });
}

export async function writeRange(input: WriteRangeInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const rows = input.values.length;
  const columns = input.values.reduce((max, row) => Math.max(max, row.length), 0);
  const grid: Array<Array<CellValue | null>> = input.values.map((row) => [...row, ...Array<null>(columns - row.length).fill(null)]);

  const anchor = rangeOf(sheet, input.address);
  const anchorGeometry = geometryOf(anchor);
  if (input.mode === "values" && anchorGeometry.rowCount * anchorGeometry.columnCount > 1 && (anchorGeometry.rowCount !== rows || anchorGeometry.columnCount !== columns)) {
    throw new ToolFailure("invalid_arguments", `address ${input.address} is ${anchorGeometry.rowCount}x${anchorGeometry.columnCount} but values are ${rows}x${columns}; use a matching address, a single anchor cell, or mode \`top_left\`.`);
  }
  const geometry: Geometry = { ...anchorGeometry, rowCount: rows, columnCount: columns };
  const target = blockOf(sheet, geometry, 0, rows, columns);

  // Validate everything that can fail before the first change is made.
  const notes = Object.entries(input.notes ?? {});
  for (const [address] of notes) {
    const cell = parseCell(address);
    const inside = cell !== null && cell.row - 1 >= geometry.rowIndex && cell.row - 1 < geometry.rowIndex + rows && cell.col - 1 >= geometry.columnIndex && cell.col - 1 < geometry.columnIndex + columns;
    if (!inside) throw new ToolFailure("invalid_arguments", `note address '${address}' is not a single cell inside the written range`);
  }
  assertCanWrite(target, geometry, input.allowOverwrite);

  try {
    assignGrid(sheet, target, geometry, grid);
  } catch (error) {
    if (error instanceof ToolFailure) throw error;
    const reason = error instanceof Error ? error.message : String(error);
    throw new ToolFailure("office_error", `The write stopped part-way (${reason}). Some of ${input.address} may already hold the new data: read it back, then repeat the write with allowOverwrite=true.`);
  }
  for (const [address, text] of notes) {
    const cell = sheet.Range(address);
    try { cell.ClearComments(); } catch { /* no note yet */ }
    cell.AddComment(text);
  }

  const formulaStrings = grid.flat().filter(isFormulaString).length;
  const report = formulaStrings > 0
    ? await reportFormulaResults(sheet, geometry, [`${formulaStrings} value(s) starting with "=" were stored as formulas. To store literal text, prefix it with an apostrophe.`])
    : {};
  return { sheet: String(sheet.Name), address: addressOf(target), rowsWritten: rows, columnsWritten: columns, ...(notes.length > 0 ? { notesWritten: notes.length } : {}), ...report };
}

export async function setFormula(input: SetFormulaInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const range = rangeOf(sheet, input.address);
  const geometry = geometryOf(range);
  assertCanWrite(range, geometry, input.allowOverwrite);
  const formula = input.formula.startsWith("=") ? input.formula : `=${input.formula}`;
  // One formula for the whole range: WPS adjusts the relative references per cell, as filling would.
  range.Formula = formula;
  const report = await reportFormulaResults(sheet, geometry);
  return { sheet: String(sheet.Name), address: addressOf(range), formula, ...report };
}

export async function clearRange(input: ClearRangeInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const range = rangeOf(sheet, input.address);
  if (input.clearType === "contents") range.ClearContents();
  else if (input.clearType === "formats") range.ClearFormats();
  else range.Clear();
  return { sheet: String(sheet.Name), address: addressOf(range), clearType: input.clearType };
}

const PASTE = { values: XL.pasteValues, formulas: XL.pasteFormulas, formats: XL.pasteFormats } as const;

export async function copyTo(input: CopyToInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const source = rangeOf(sheet, input.source);
  const destination = rangeOf(sheet, input.destination);
  const s = geometryOf(source), d = geometryOf(destination);
  // Copying formats alone never overwrites anything; the other kinds refuse to replace data unless told to.
  if (input.copyType !== "formats") {
    const inSource = (row: number, column: number) => row >= s.rowIndex && row < s.rowIndex + s.rowCount && column >= s.columnIndex && column < s.columnIndex + s.columnCount;
    assertCanWrite(destination, d, input.allowOverwrite, inSource);
  }
  try {
    if (input.copyType === "all") {
      source.Copy(destination);
    } else {
      source.Copy();
      destination.PasteSpecial(PASTE[input.copyType]);
    }
  } finally {
    wpsApp().CutCopyMode = false;
  }
  return { sheet: String(sheet.Name), source: addressOf(source), destination: addressOf(destination), copyType: input.copyType };
}
