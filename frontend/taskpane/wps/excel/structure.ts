import {
  columnToNumber,
  numberToColumn,
  type FilterCriteria,
  type FilterRangeInput,
  type InsertRowsInput,
  type ManageSheetInput,
  type MergeRangeInput,
  type ModifyStructureInput,
  type SortRangeInput,
} from "../../../../protocol/src/index.js";
import { ToolFailure } from "../../executor/common.js";
import { filterCriterion, relativeColumn } from "../../executor/data.js";
import { wpsApp, type WpsObject } from "../api.js";
import { XL, addressOf, blockOf, findSheet, geometryOf, quietly, rangeOf, sheetOf, toColor, usedRangeOf, visibilityOf, workbook, worksheets } from "./model.js";
import { assertCanWrite } from "./write.js";

export async function insertRows(input: InsertRowsInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const rowNumber = Number.parseInt(input.at.replace(/[^0-9]/g, ""), 10);
  if (!Number.isFinite(rowNumber)) throw new ToolFailure("invalid_arguments", `cannot parse row reference '${input.at}'`);
  const start = input.position === "above" ? rowNumber : rowNumber + 1;
  const end = start + input.count - 1;
  sheet.Range(`${start}:${end}`).Insert(XL.shiftDown);
  return { sheet: String(sheet.Name), at: input.at, count: input.count, shiftedRange: `${start}:${end}` };
}

/** Freeze panes belong to the window, which shows the open sheet: show the sheet for the change, then go back to the one that was open. */
function onWindowOf<T>(sheet: WpsObject, work: (window: WpsObject) => T): T {
  const app = wpsApp();
  const previous = app.ActiveSheet;
  const switched = previous.Name !== sheet.Name;
  if (switched) sheet.Activate();
  try { return work(app.ActiveWindow); } finally { if (switched) previous.Activate(); }
}

export async function modifyStructure(input: ModifyStructureInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const isRows = input.dimension === "rows";
  let target: string;

  if (input.operation === "show_levels") {
    // Outline level to show: 1 collapses every group, higher levels expand progressively.
    if (isRows) sheet.Outline.ShowLevels(input.count, 0);
    else sheet.Outline.ShowLevels(0, input.count);
    target = `${input.dimension} outline level ${input.count}`;
  } else if (input.operation === "unfreeze") {
    onWindowOf(sheet, (window) => { window.FreezePanes = false; });
    target = "all panes";
  } else if (input.operation === "freeze") {
    onWindowOf(sheet, (window) => {
      window.FreezePanes = false;
      window.SplitRow = isRows ? input.count : 0;
      window.SplitColumn = isRows ? 0 : input.count;
      window.FreezePanes = true;
    });
    target = `first ${input.count} ${input.dimension}`;
  } else {
    const ref = input.reference!;
    const first = isRows ? Number(ref) : columnToNumber(ref);
    // `insert` after the reference starts one row/column later.
    const start = input.operation === "insert" && input.position === "after" ? first + 1 : first;
    const end = start + input.count - 1;
    const address = isRows ? `${start}:${end}` : `${numberToColumn(start)}:${numberToColumn(end)}`;
    const range = sheet.Range(address);
    switch (input.operation) {
      case "insert": range.Insert(isRows ? XL.shiftDown : XL.shiftToRight); break;
      case "delete": range.Delete(isRows ? XL.shiftUp : XL.shiftToLeft); break;
      case "group": (isRows ? range.Rows : range.Columns).Group(); break;
      case "ungroup": (isRows ? range.Rows : range.Columns).Ungroup(); break;
      case "hide":
      case "unhide": (isRows ? range.EntireRow : range.EntireColumn).Hidden = input.operation === "hide"; break;
    }
    target = address;
  }
  return { sheet: String(sheet.Name), operation: input.operation, target };
}

function assertNameFree(name: string): void {
  if (findSheet(name)) throw new ToolFailure("invalid_arguments", `a sheet named '${name}' already exists`);
}

/** Put `sheet` at the 0-based `position` among the sheets (the last place when it is past the end). */
function moveTo(sheet: WpsObject, position: number): void {
  const others = worksheets().filter((candidate) => candidate.Name !== sheet.Name);
  if (position >= others.length) sheet.Move(undefined, others[others.length - 1]);
  else sheet.Move(others[position]);
}

export async function manageSheet(input: ManageSheetInput): Promise<unknown> {
  const book = workbook();
  const visibleCount = () => worksheets().filter((sheet) => visibilityOf(sheet) === "Visible").length;

  if (input.operation === "add") {
    if (input.name) assertNameFree(input.name);
    const sheets = worksheets();
    const added = book.Worksheets.Add(undefined, sheets[sheets.length - 1]);
    if (input.name) added.Name = input.name;
    if (input.position !== undefined) moveTo(added, input.position);
    return { operation: "add", sheet: String(added.Name), position: added.Index - 1 };
  }

  const sheet = sheetOf(input.sheet);
  const name = String(sheet.Name);
  const result: Record<string, unknown> = { operation: input.operation, sheet: name };

  switch (input.operation) {
    case "delete": {
      if (!input.confirmDelete) {
        const used = usedRangeOf(sheet);
        const range = used ? addressOf(used) : null;
        throw new ToolFailure("confirmation_required", `Deleting sheet '${name}' removes ${range ? `its data (${range})` : "an empty sheet"}. Ask the user to confirm, then retry with confirmDelete=true.`, { sheet: name, usedRange: range });
      }
      if (visibleCount() <= 1 && visibilityOf(sheet) === "Visible") throw new ToolFailure("invalid_arguments", "cannot delete the last visible sheet");
      quietly(() => sheet.Delete());
      break;
    }
    case "rename":
      assertNameFree(input.newName!);
      sheet.Name = input.newName!;
      result.sheet = input.newName;
      result.previousName = name;
      break;
    case "duplicate": {
      if (input.name) assertNameFree(input.name);
      sheet.Copy(undefined, sheet);
      const copy = wpsApp().ActiveSheet;
      if (input.name) copy.Name = input.name;
      if (input.position !== undefined) moveTo(copy, input.position);
      result.duplicate = String(copy.Name);
      result.position = copy.Index - 1;
      return result;
    }
    case "move":
      moveTo(sheet, input.position!);
      break;
    case "activate":
      sheet.Activate();
      break;
    case "hide":
      if (visibleCount() <= 1) throw new ToolFailure("invalid_arguments", "cannot hide the last visible sheet");
      sheet.Visible = XL.hidden;
      break;
    case "show":
      sheet.Visible = XL.visible;
      break;
    case "set_tab_color":
      if (input.tabColor === "none") sheet.Tab.ColorIndex = XL.clearNone;
      else sheet.Tab.Color = toColor(input.tabColor!);
      break;
  }
  return result;
}

export async function mergeRange(input: MergeRangeInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const range = rangeOf(sheet, input.address);
  const g = geometryOf(range);
  if (input.operation === "merge") {
    if (g.rowCount * g.columnCount < 2) throw new ToolFailure("invalid_arguments", "merge needs at least two cells");
    if (!input.allowOverwrite) {
      // Merging keeps only the top-left value (per row when merging across); everything else is lost.
      const keepers = (row: number, column: number) => (input.across ? column === g.columnIndex : row === g.rowIndex && column === g.columnIndex);
      assertCanWrite(range, g, false, keepers);
    }
    quietly(() => range.Merge(input.across));
  } else {
    range.UnMerge();
  }
  return { sheet: String(sheet.Name), address: addressOf(range), operation: input.operation };
}

export async function sortRange(input: SortRangeInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const range = rangeOf(sheet, input.address);
  const g = geometryOf(range);
  const sort = sheet.Sort;
  sort.SortFields.Clear();
  for (const key of input.keys) {
    const column = relativeColumn(key.column, g.columnIndex, g.columnCount, input.address);
    sort.SortFields.Add(blockOf(sheet, g, 0, g.rowCount, 1, column), 0, key.ascending ? 1 : 2);
  }
  sort.SetRange(range);
  sort.Header = input.hasHeaders ? 1 : 2;
  sort.MatchCase = input.matchCase;
  sort.Apply();
  return { sheet: String(sheet.Name), address: addressOf(range), sortedBy: input.keys.map((k) => `${k.column.toUpperCase()} ${k.ascending ? "asc" : "desc"}`) };
}

/** `AutoFilter(field, criteria1, operator, criteria2)` arguments for what the model asked for. */
function filterArguments(criteria: FilterCriteria): unknown[] {
  if ("values" in criteria) return [criteria.values, XL.filterValues];
  if ("top" in criteria) return [String(criteria.top.n), XL[criteria.top.kind]];
  for (const c of criteria.conditions) {
    if (!["blank", "nonBlank"].includes(c.operator) && c.value === undefined) throw new ToolFailure("invalid_arguments", `filter condition '${c.operator}' needs a value`);
  }
  const [first, second] = criteria.conditions;
  return [filterCriterion(first!.operator, first!.value), second ? (criteria.join === "or" ? XL.filterOr : XL.filterAnd) : XL.filterAnd, ...(second ? [filterCriterion(second.operator, second.value)] : [])];
}

/** Where a filter lives: on the sheet, or on the table that covers the range (a table keeps its own filter). */
interface FilterTarget {
  on(): boolean;
  filtering(): boolean;
  filter(): WpsObject;
  setOn(range: WpsObject | null, on: boolean): void;
}

function filterTarget(sheet: WpsObject, range: WpsObject | null): FilterTarget {
  const tables = (): WpsObject[] => {
    const list: WpsObject[] = [];
    for (let i = 1, count = sheet.ListObjects.Count; i <= count; i++) list.push(sheet.ListObjects.Item(i));
    return list;
  };
  const touching = (table: WpsObject) => { try { return Boolean(range && wpsApp().Intersect(table.Range, range)); } catch { return false; } };
  // Tables are looked at only when a range names one or no sheet filter is on.
  const table = range ? tables().find(touching) : sheet.AutoFilterMode ? undefined : (() => { const all = tables(); return all.find((candidate) => candidate.ShowAutoFilter && candidate.AutoFilter?.FilterMode) ?? all.find((candidate) => candidate.ShowAutoFilter); })();
  if (table) {
    return {
      on: () => Boolean(table.ShowAutoFilter),
      filtering: () => Boolean(table.ShowAutoFilter && table.AutoFilter?.FilterMode),
      filter: () => table.AutoFilter,
      setOn: (_range, on) => { table.ShowAutoFilter = on; },
    };
  }
  return {
    on: () => Boolean(sheet.AutoFilterMode),
    filtering: () => Boolean(sheet.FilterMode),
    filter: () => sheet.AutoFilter,
    setOn: (target, on) => { if (on) target?.AutoFilter(); else sheet.AutoFilterMode = false; },
  };
}

/** The filtered range and how many data rows show; best effort, never fails the call. */
function describeFilter(target: FilterTarget): Record<string, unknown> {
  try {
    if (!target.on()) return { enabled: false };
    const range = target.filter().Range;
    const out: Record<string, unknown> = { enabled: true, filteredRange: addressOf(range), dataRows: Math.max(0, range.Rows.Count - 1) };
    try { out.visibleRows = Math.max(0, range.Columns.Item(1).SpecialCells(XL.cellVisible).Count - 1); } catch { /* every row hidden */ out.visibleRows = 0; }
    return out;
  } catch {
    return {};
  }
}

export async function filterRange(input: FilterRangeInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const range = input.address ? rangeOf(sheet, input.address) : null;
  const target = filterTarget(sheet, range);
  switch (input.operation) {
    case "clear":
      if (target.filtering()) target.filter().ShowAllData();
      break;
    case "reapply":
      if (target.on()) target.filter().ApplyFilter();
      break;
    case "remove":
      target.setOn(range, false);
      break;
    case "apply": {
      const g = geometryOf(range!);
      // `AutoFilter()` on a sheet that already filters would turn the filter off, so a different range starts clean and the same one is left on.
      if (target.on() && addressOf(target.filter().Range) !== addressOf(range!)) target.setOn(range, false);
      if (input.criteria && input.column) {
        const field = relativeColumn(input.column, g.columnIndex, g.columnCount, input.address!) + 1;
        range!.AutoFilter(field, ...filterArguments(input.criteria));
      } else if (!target.on()) {
        target.setOn(range, true);
      }
      break;
    }
  }
  return {
    sheet: String(sheet.Name),
    operation: input.operation,
    ...(input.address ? { address: input.address } : {}),
    ...(input.column && input.criteria ? { column: input.column, criteria: input.criteria } : {}),
    ...(input.operation === "remove" ? { enabled: false } : describeFilter(target)),
  };
}
