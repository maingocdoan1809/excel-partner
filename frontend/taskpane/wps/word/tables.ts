import type { EditTableInput, InsertTableInput } from "../../../../protocol/src/index.js";
import { ToolFailure } from "../../executor/common.js";
import { assertParagraphIndex, clip, fitResult } from "../../executor/word/common.js";
import { attempt, type WpsObject } from "../api.js";
import { document, paragraphAt, paragraphCount, plainText, setNormalStyle } from "./model.js";

const CELL_READ_LIMIT = 500;
/** `WdLineStyle` single, for the grid of a table that has no style of its own. */
const SINGLE_LINE = 1;

const tablesOf = (): WpsObject => document().Tables;
const tableCount = (): number => Number(tablesOf().Count);

/** A cell's text without the end-of-cell mark Writer keeps in it. */
const cellText = (cell: WpsObject): string => plainText(cell.Range.Text);

/** The table as a grid of texts, read cell by cell so a merged cell does not break it. */
function readGrid(table: WpsObject): { values: string[][]; rows: number; columns: number } {
  const cells = table.Range.Cells;
  const placed: Array<{ row: number; column: number; text: string }> = [];
  let rows = 0, columns = 0;
  for (let i = 1; i <= Number(cells.Count); i++) {
    const cell = cells.Item(i);
    const row = Number(cell.RowIndex), column = Number(cell.ColumnIndex);
    placed.push({ row, column, text: cellText(cell) });
    rows = Math.max(rows, row);
    columns = Math.max(columns, column);
  }
  const values = Array.from({ length: rows }, () => Array<string>(columns).fill(""));
  for (const { row, column, text } of placed) values[row - 1]![column - 1] = text;
  return { values, rows, columns };
}

/** The new, empty paragraph a table goes into: after paragraph `after`, or at the end of the document. */
function holderRange(after: number | undefined): WpsObject {
  const total = paragraphCount();
  if (after !== undefined) {
    assertParagraphIndex(after, total, "after_paragraph");
    paragraphAt(after).Range.InsertParagraphAfter();
    const holder = paragraphAt(after + 1);
    setNormalStyle(holder);
    return holder.Range;
  }
  document().Content.InsertParagraphAfter();
  const holder = paragraphAt(total);
  setNormalStyle(holder);
  return holder.Range;
}

export async function insertTable(input: InsertTableInput): Promise<unknown> {
  const values = input.values;
  const rows = values.length;
  const columns = values[0]!.length;
  const header = input.header_row ?? true;
  const after = input.after_paragraph;

  const range = holderRange(after);
  const start = Number(range.Start);
  const table = tablesOf().Add(range, rows, columns);
  values.forEach((row, r) => row.forEach((value, c) => { table.Cell(r + 1, c + 1).Range.Text = value; }));
  if (header) attempt(() => { table.Rows.Item(1).HeadingFormat = true; table.Rows.Item(1).Range.Font.Bold = true; }, undefined);

  let styleNote: string | undefined;
  if (input.style) {
    try { table.Style = input.style; } catch { styleNote = `The table was inserted, but the style “${input.style}” could not be applied (check the exact style name).`; }
  } else {
    // Without a style a new table has no lines; the Office tool's tables show a grid.
    attempt(() => { table.Borders.Enable = true; table.Borders.InsideLineStyle = SINGLE_LINE; table.Borders.OutsideLineStyle = SINGLE_LINE; }, undefined);
  }

  let tableIndex: number | null = null;
  for (let i = 1; i <= tableCount(); i++) if (Number(tablesOf().Item(i).Range.Start) >= start) { tableIndex = i - 1; break; }
  return {
    summary: `Inserted a ${rows}×${columns} table${after !== undefined ? ` after paragraph ${after}` : " at the end"}`,
    rows,
    columns,
    table_index: tableIndex,
    method: "table_api",
    ...(tableIndex === null ? { note: "The new table's index could not be told apart from similar tables; read the document to find it." } : {}),
    ...(styleNote ? { style_note: styleNote } : {}),
  };
}

const rangeOfRow = (table: WpsObject, row: number): WpsObject => table.Rows.Item(row + 1);

export async function editTable(input: EditTableInput): Promise<unknown> {
  const total = tableCount();
  if (input.table_index >= total) {
    throw new ToolFailure("range_not_found", `table_index ${input.table_index} does not exist: the document has ${total} table${total === 1 ? "" : "s"} (0..${Math.max(0, total - 1)}).`);
  }
  const table = tablesOf().Item(input.table_index + 1);
  const grid = readGrid(table);
  const { rows, columns } = grid;
  const count = input.count ?? 1;
  const checkRow = (row: number | undefined, label = "row") => {
    if (row === undefined || row < 0 || row >= rows) throw new ToolFailure("invalid_arguments", `${label} ${row} is outside the table, which has ${rows} rows (0..${rows - 1}).`);
  };
  const checkColumn = (column: number | undefined, label = "column") => {
    if (column === undefined || column < 0 || column >= columns) throw new ToolFailure("invalid_arguments", `${label} ${column} is outside the table, which has ${columns} columns (0..${columns - 1}).`);
  };

  if (input.operation === "read") {
    const shown = grid.values.map((r) => r.map((c) => clip(c, CELL_READ_LIMIT).text));
    const headerRows = attempt(() => (Boolean(table.Rows.Item(1).HeadingFormat) ? 1 : 0), 0);
    const style = attempt(() => String(table.Style?.NameLocal ?? table.Style?.Name ?? table.Style ?? ""), "");
    return fitResult(shown.length, (n) => ({
      table_index: input.table_index, rows, columns, header_rows: headerRows, style, values: shown.slice(0, n), truncated: n < shown.length,
    }));
  }

  let summary: string;
  switch (input.operation) {
    case "set_cell":
      checkRow(input.row);
      checkColumn(input.column);
      table.Cell(input.row! + 1, input.column! + 1).Range.Text = input.text!;
      summary = `Set cell (${input.row}, ${input.column}) of table ${input.table_index}`;
      break;
    case "add_rows": {
      checkRow(input.row);
      const before = input.position === "before";
      for (let i = 0; i < count; i++) {
        // Rows.Add(row) puts the new row in front of `row`; one past the last row means "at the end".
        const next = before ? input.row! : input.row! + 1;
        if (next >= Number(table.Rows.Count)) table.Rows.Add(); else table.Rows.Add(rangeOfRow(table, next));
      }
      summary = `Added ${count} row${count === 1 ? "" : "s"} ${input.position ?? "after"} row ${input.row}`;
      break;
    }
    case "delete_rows":
      checkRow(input.row);
      if (input.row! + count > rows) throw new ToolFailure("invalid_arguments", `Cannot delete ${count} rows from row ${input.row}: the table has ${rows} rows.`);
      if (count >= rows) throw new ToolFailure("invalid_arguments", "That would delete every row; use operation delete_table to remove the table.");
      for (let i = 0; i < count; i++) rangeOfRow(table, input.row!).Delete();
      summary = `Deleted ${count} row${count === 1 ? "" : "s"} from row ${input.row}`;
      break;
    case "add_columns": {
      checkColumn(input.column);
      const before = input.position === "before";
      for (let i = 0; i < count; i++) {
        const next = before ? input.column! : input.column! + 1;
        if (next >= Number(table.Columns.Count)) table.Columns.Add(); else table.Columns.Add(table.Columns.Item(next + 1));
      }
      summary = `Added ${count} column${count === 1 ? "" : "s"} ${input.position ?? "after"} column ${input.column}`;
      break;
    }
    case "delete_columns":
      checkColumn(input.column);
      if (input.column! + count > columns) throw new ToolFailure("invalid_arguments", `Cannot delete ${count} columns from column ${input.column}: the table has ${columns} columns.`);
      if (count >= columns) throw new ToolFailure("invalid_arguments", "That would delete every column; use operation delete_table to remove the table.");
      for (let i = 0; i < count; i++) table.Columns.Item(input.column! + 1).Delete();
      summary = `Deleted ${count} column${count === 1 ? "" : "s"} from column ${input.column}`;
      break;
    case "merge":
      checkRow(input.row);
      checkRow(input.to_row, "to_row");
      checkColumn(input.column);
      checkColumn(input.to_column, "to_column");
      if (input.to_row! < input.row! || input.to_column! < input.column!) throw new ToolFailure("invalid_arguments", "to_row / to_column must not be before row / column.");
      table.Cell(input.row! + 1, input.column! + 1).Merge(table.Cell(input.to_row! + 1, input.to_column! + 1));
      summary = `Merged cells (${input.row}, ${input.column}) to (${input.to_row}, ${input.to_column})`;
      break;
    case "delete_table":
      table.Delete();
      return { summary: `Deleted table ${input.table_index}`, deleted: true, table_index: input.table_index, note: "Table indexes after this one have shifted." };
    case "set_style":
      table.Style = input.style!;
      summary = `Set table ${input.table_index} style to “${input.style}”`;
      break;
    default:
      throw new ToolFailure("invalid_arguments", `Unknown table operation ${String(input.operation)}.`);
  }
  const after = readGrid(table);
  return { summary, table_index: input.table_index, rows: after.rows, columns: after.columns };
}
