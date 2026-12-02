import {
  AnalyzeError,
  EXECUTOR_CAPS,
  RangeAnalyzer,
  columnLetter,
  isDateFormat,
  splitSheetAddress,
  type AnalyzeColumn,
  type AnalyzeRangeInput,
  type CellValue,
  type CheckFormulaConsistencyInput,
  type FindErrorsInput,
  type GetCellRangesInput,
  type TraceFormulaInput,
} from "../../../../protocol/src/index.js";
import { auditConsistency, auditErrors, cellAddress, type Scan } from "../../executor/audit.js";
import { ToolFailure, isErrorValue } from "../../executor/common.js";
import { groupByRectangles, modalBaseline, toBorders, toStyle, type BorderOut, type CellProps, type StyleOut } from "../../executor/styles.js";
import { attempt, wpsApp, type WpsObject } from "../api.js";
import { XL, addressOf, blockOf, findSheet, fromColor, geometryOf, readFormulas, readValues, rangeOf, scanCells, sheetOf, usedRangeOf } from "./model.js";

/** The audits are the executor's own; WPS only says how to walk its cells. */
function scanner(target: { sheet?: FindErrorsInput["sheet"]; address?: string }, formulas: boolean): Scan {
  return (visit) => scanCells(target, { formulas, errors: true }, visit);
}

export const findErrors = async (input: FindErrorsInput): Promise<unknown> => auditErrors(input, scanner(input, true));
export const checkFormulaConsistency = async (input: CheckFormulaConsistencyInput): Promise<unknown> => auditConsistency(input, scanner(input, true));

/* -------------------------------------------------------------------------- */
/* analyze_range                                                               */
/* -------------------------------------------------------------------------- */

const valueType = (value: CellValue): string => (value === "" ? "Empty" : typeof value === "number" ? "Double" : typeof value === "boolean" ? "Boolean" : isErrorValue(value) ? "Error" : "String");

export async function analyzeRange(input: AnalyzeRangeInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const full = rangeOf(sheet, input.address);
  const g = geometryOf(full);
  const headerRows = input.headerRow ? 1 : 0;
  if (g.rowCount <= headerRows) throw new ToolFailure("invalid_arguments", `${addressOf(full)} has no data rows${headerRows ? " below the header row" : ""}.`);

  const header = input.headerRow ? readValues(blockOf(sheet, g, 0, 1)) : null;
  const columns: AnalyzeColumn[] = Array.from({ length: g.columnCount }, (_, index) => {
    const letter = columnLetter(g.columnIndex + index);
    const title = header ? String(header[0]?.[index] ?? "").trim() : "";
    // The number format of the first data row tells which columns hold dates.
    const format = attempt(() => String(blockOf(sheet, g, headerRows, 1, 1, index).NumberFormat ?? ""), "");
    return { index, letter, name: title || letter, dateLike: isDateFormat(format) };
  });

  let analyzer: RangeAnalyzer;
  try { analyzer = new RangeAnalyzer(columns, input); }
  catch (error) { throw error instanceof AnalyzeError ? new ToolFailure("invalid_arguments", error.message) : error; }

  const dataRows = g.rowCount - headerRows;
  const scanRows = Math.min(dataRows, Math.max(1, Math.floor(EXECUTOR_CAPS.searchScanCells / g.columnCount)));
  const blockRows = Math.max(1, Math.floor(EXECUTOR_CAPS.readCells / g.columnCount));
  try {
    for (let start = 0; start < scanRows; start += blockRows) {
      const rows = Math.min(blockRows, scanRows - start);
      const values = readValues(blockOf(sheet, g, headerRows + start, rows));
      analyzer.add(values, values.map((row) => row.map(valueType)), g.rowIndex + headerRows + start + 1);
    }
    const result = analyzer.result();
    const truncated = scanRows < dataRows;
    if (truncated) (result.notes as string[]).push(`Only the first ${scanRows} of ${dataRows} data rows were scanned (cell limit); narrow the address to cover the rest.`);
    return { sheet: String(sheet.Name), address: addressOf(full), mode: input.mode, headerRow: input.headerRow, dataRows, truncated, ...result };
  } catch (error) {
    throw error instanceof AnalyzeError ? new ToolFailure("invalid_arguments", error.message) : error;
  }
}

/* -------------------------------------------------------------------------- */
/* trace_formula                                                               */
/* -------------------------------------------------------------------------- */

/** A range whose own precedents or dependents are followed in the next step: bigger ones are shown but not opened up. */
const EXPAND_CELLS = 400;

interface TraceNode {
  direction: "precedents" | "dependents";
  level: number;
  address: string;
  cells: number;
  formula?: string;
  value?: unknown;
}

const keyOf = (address: string): string => address.replace(/\$/g, "").replace(/^'|'(?=!)/g, "").toUpperCase();

/** Where a range's direct precedents or dependents are, as `Sheet!A1` addresses; WPS throws when there are none. */
function neighbours(range: WpsObject, direction: "precedents" | "dependents"): string[] {
  const found = attempt<WpsObject>(() => (direction === "precedents" ? range.DirectPrecedents : range.DirectDependents), null);
  if (!found) return [];
  const addresses: string[] = [];
  for (let i = 1; i <= Number(found.Areas.Count); i++) addresses.push(String(found.Areas.Item(i).Address(false, false, 1, true)).replace(/\[[^\]]*\]/g, ""));
  return addresses;
}

export async function traceFormula(input: TraceFormulaInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const origin = rangeOf(sheet, input.address);
  const at = (address: string): WpsObject => {
    const { sheet: name, range } = splitSheetAddress(address);
    const target = name ? findSheet(name) : sheet;
    if (!target) throw new ToolFailure("sheet_not_found", `there is no sheet named '${name}'`);
    return rangeOf(target, range);
  };
  const qualified = (range: WpsObject): string => String(range.Address(false, false, 1, true)).replace(/\[[^\]]*\]/g, "");
  const nodes: TraceNode[] = [];
  const notes: string[] = [];
  let truncated = false;
  const formula = String(origin.Formula ?? "");
  if (!formula.startsWith("=") && input.direction !== "dependents") notes.push(`${addressOf(origin)} holds no formula, so it has no precedents.`);

  for (const direction of input.direction === "both" ? ["precedents", "dependents"] as const : [input.direction]) {
    const seen = new Set<string>([keyOf(qualified(origin))]);
    let frontier: WpsObject[] = [origin];
    for (let level = 1; level <= input.depth && frontier.length && !truncated; level++) {
      const found: string[] = [];
      for (const range of frontier) for (const address of neighbours(range, direction)) if (!seen.has(keyOf(address))) { seen.add(keyOf(address)); found.push(address); }
      const room = input.limit - nodes.length;
      if (found.length > room) { truncated = true; found.length = Math.max(0, room); }
      const ranges = found.map(at);
      for (const range of ranges) {
        const cells = Number(range.Cells.Count);
        const node: TraceNode = { direction, level, address: qualified(range), cells };
        if (cells === 1) {
          const text = String(range.Formula ?? "");
          if (text.startsWith("=")) node.formula = text;
          node.value = readValues(range)[0]?.[0] ?? null;
        }
        nodes.push(node);
      }
      frontier = ranges.filter((range) => Number(range.Cells.Count) <= EXPAND_CELLS);
      if (frontier.length < ranges.length) notes.push(`Ranges of more than ${EXPAND_CELLS} cells are listed but not followed further.`);
    }
  }
  if (truncated) notes.push(`Stopped at ${input.limit} cells and ranges; trace a nearer cell or lower the depth for the rest.`);
  return {
    sheet: String(sheet.Name), address: addressOf(origin), ...(formula.startsWith("=") ? { formula } : {}), value: readValues(origin)[0]?.[0] ?? null,
    direction: input.direction, depth: input.depth, nodes, truncated, notes: [...new Set(notes)],
  };
}

/* -------------------------------------------------------------------------- */
/* get_cell_ranges                                                             */
/* -------------------------------------------------------------------------- */

const ALIGNMENT: Record<number, string> = { [XL.left]: "Left", [XL.center]: "Center", [XL.right]: "Right", [XL.justify]: "Justify", [XL.general]: "General" };
const LINE: Record<number, string> = { [1]: "Continuous", [-4115]: "Dash", [-4118]: "Dot", [-4119]: "Double", [XL.clearNone]: "None" };
const WEIGHT: Record<number, string> = { 1: "Hairline", 2: "Thin", [-4138]: "Medium", 4: "Thick" };
const SIDES = { top: XL.edgeTop, bottom: XL.edgeBottom, left: XL.edgeLeft, right: XL.edgeRight } as const;

/** What WPS reports about one cell, in the shape the shared style summary reads (Office.js's cell properties). */
function propsOf(cell: WpsObject): CellProps {
  const borders: NonNullable<NonNullable<CellProps["format"]>["borders"]> = {};
  for (const [side, edge] of Object.entries(SIDES) as Array<[keyof typeof SIDES, number]>) {
    const border = cell.Borders.Item(edge);
    borders[side] = { style: LINE[Number(border.LineStyle)] ?? "Continuous", weight: WEIGHT[Number(border.Weight)] ?? "Thin", color: fromColor(Number(border.Color)) };
  }
  const underline = Number(cell.Font.Underline);
  return {
    format: {
      font: {
        bold: Boolean(cell.Font.Bold), italic: Boolean(cell.Font.Italic), color: fromColor(Number(cell.Font.Color)), name: String(cell.Font.Name), size: Number(cell.Font.Size),
        underline: underline === XL.underlineSingle ? "Single" : underline === 4 ? "Double" : "None", strikethrough: Boolean(cell.Font.Strikethrough),
      },
      fill: { color: Number(cell.Interior.ColorIndex) === XL.clearNone ? "#FFFFFF" : fromColor(Number(cell.Interior.Color)) },
      horizontalAlignment: ALIGNMENT[Number(cell.HorizontalAlignment)] ?? "General",
      borders,
    },
  };
}

/** Address -> note text for the sheet; empty when there are none or this WPS cannot list them. */
function notesOf(sheet: WpsObject): Map<string, string> {
  const notes = new Map<string, string>();
  attempt(() => {
    const comments = sheet.Comments;
    for (let i = 1; i <= Math.min(Number(comments.Count), 2_000); i++) {
      const comment = comments.Item(i);
      notes.set(String(comment.Parent.Address(false, false)), String(typeof comment.Text === "function" ? comment.Text() : comment.Text));
    }
  }, undefined);
  return notes;
}

type CellEntry = CellValue | [CellValue, string] | [CellValue, string, string];

export async function getCellRanges(input: GetCellRangesInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const used = usedRangeOf(sheet);
  const cells: Record<string, CellEntry> = {};
  const styled: Array<{ row: number; col: number; props: CellProps[][]; numberFormats: string[][] }> = [];
  let counted = 0;
  let nextRanges: string[] | undefined;
  const notes = used ? notesOf(sheet) : new Map<string, string>();

  if (used) {
    for (let i = 0; i < input.ranges.length; i++) {
      const hit = attempt(() => wpsApp().Intersect(rangeOf(sheet, input.ranges[i]!), used) ?? null, null);
      if (!hit) continue;
      const g = geometryOf(hit);
      const perChunk = Math.max(1, Math.floor(EXECUTOR_CAPS.readCells / g.columnCount));
      for (let offset = 0; offset < g.rowCount; offset += perChunk) {
        const rows = Math.min(perChunk, g.rowCount - offset);
        const firstRow = g.rowIndex + offset;
        const chunk = blockOf(sheet, g, offset, rows);
        const values = readValues(chunk);
        const formulas = readFormulas(chunk);
        let kept = 0;
        for (let r = 0; r < rows; r++) {
          for (let c = 0; c < g.columnCount; c++) {
            const formula = formulas[r]?.[c] ?? "";
            const value = values[r]?.[c] ?? "";
            if (formula === "" && value === "") continue;
            const address = cellAddress(firstRow + r, g.columnIndex + c);
            const note = notes.get(address);
            cells[address] = formula.startsWith("=")
              ? note !== undefined ? [value, formula, note] : [value, formula]
              : note !== undefined ? [value, "", note] : value;
            counted++;
          }
          kept++;
          if (counted >= input.cellLimit) break;
        }
        if (input.includeStyles) {
          const props: CellProps[][] = [], numberFormats: string[][] = [];
          for (let r = 0; r < kept; r++) {
            const propRow: CellProps[] = [], formatRow: string[] = [];
            for (let c = 0; c < g.columnCount; c++) {
              const cell = chunk.Cells.Item(r + 1, c + 1);
              propRow.push(propsOf(cell));
              formatRow.push(String(cell.NumberFormat ?? "General"));
            }
            props.push(propRow);
            numberFormats.push(formatRow);
          }
          styled.push({ row: firstRow, col: g.columnIndex, props, numberFormats });
        }
        if (counted >= input.cellLimit) {
          const remaining: string[] = [];
          const nextRow = firstRow + kept;
          if (nextRow < g.rowIndex + g.rowCount) remaining.push(`${cellAddress(nextRow, g.columnIndex)}:${cellAddress(g.rowIndex + g.rowCount - 1, g.columnIndex + g.columnCount - 1)}`);
          remaining.push(...input.ranges.slice(i + 1));
          if (remaining.length > 0) nextRanges = remaining;
          i = input.ranges.length;
          break;
        }
      }
    }
  }

  const result: Record<string, unknown> = {
    sheet: String(sheet.Name), dimension: used ? addressOf(used) : null, cells, hasMore: nextRanges !== undefined, ...(nextRanges ? { nextRanges } : {}),
  };
  if (input.includeStyles) {
    const base = modalBaseline(styled.flatMap((chunk) => chunk.props));
    const styles: Record<string, StyleOut> = {};
    const borders: Record<string, BorderOut> = {};
    for (const { row, col, props, numberFormats } of styled) {
      Object.assign(styles, groupByRectangles(props.map((line, r) => line.map((p, c) => toStyle(p, numberFormats[r]?.[c], base))), row, col));
      Object.assign(borders, groupByRectangles(props.map((line) => line.map(toBorders)), row, col));
    }
    result.styles = styles;
    result.borders = borders;
    result.baseline = base;
  }
  return result;
}
