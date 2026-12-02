import { numberToColumn, type RecordTestResultsInput } from "../../../../protocol/src/index.js";
import { ToolFailure } from "../../executor/common.js";
import { planRecord, recordSummary, refuseOverwrite, rememberWritten, safe } from "../../executor/test-results.js";
import { attempt, type WpsObject } from "../api.js";
import { XL, findSheet, geometryOf, rangeOf, readValues, usedRangeOf } from "./model.js";

/** The look of a header cell: its font, fill and alignment, but not its merge or borders, so a merged title cell is never spread. */
function copyLook(from: WpsObject, to: WpsObject): void {
  const font = from.Font;
  attempt(() => {
    to.Font.Bold = font.Bold;
    to.Font.Color = font.Color;
    to.Font.Name = font.Name;
    to.Font.Size = font.Size;
    if (Number(from.Interior.ColorIndex) !== XL.clearNone) to.Interior.Color = from.Interior.Color;
    to.HorizontalAlignment = from.HorizontalAlignment;
    to.VerticalAlignment = from.VerticalAlignment;
    to.WrapText = from.WrapText;
  }, undefined);
}

/**
 * `record_test_results` in WPS: progress and results into a test-case sheet of any layout. The request is checked and planned by the
 * executor's own `planRecord`, so the rules (header row, missing columns, what counts as an overwrite) are the Office pane's.
 */
export async function recordTestResults(input: RecordTestResultsInput): Promise<unknown> {
  const sheet = findSheet(input.sheet);
  if (!sheet) throw new ToolFailure("sheet_not_found", `Sheet '${input.sheet}' was not found.`);
  const used = usedRangeOf(sheet);
  if (!used) throw new ToolFailure("range_not_found", `Sheet '${input.sheet}' is empty.`);
  const g = geometryOf(used);
  const lastRow = g.rowIndex + g.rowCount;
  const lastColumn = g.columnIndex + g.columnCount;
  if (input.headerRow > lastRow) throw new ToolFailure("invalid_arguments", `headerRow ${input.headerRow} is below the last used row (${lastRow}).`);

  const headers = readValues(rangeOf(sheet, `A${input.headerRow}:${numberToColumn(lastColumn)}${input.headerRow}`), false)[0] ?? [];
  const plan = planRecord(input, { lastRow, lastColumn }, headers);
  const cellOf = (target: { row: number; column: number }): WpsObject => sheet.Cells.Item(target.row, target.column + 1);

  refuseOverwrite(input, plan.targets, (target) => {
    const cell = cellOf(target);
    return { formula: cell.Formula, value: cell.Value2 };
  });

  const model = sheet.Cells.Item(input.headerRow, plan.lastHeader + 1);
  for (const { column, text } of plan.newColumns) {
    const cell = sheet.Cells.Item(input.headerRow, column + 1);
    cell.Value2 = text;
    copyLook(model, cell);
  }
  for (const target of plan.targets) cellOf(target).Value2 = safe(target.value);
  rememberWritten(input, plan.targets);
  return recordSummary(input, plan);
}
