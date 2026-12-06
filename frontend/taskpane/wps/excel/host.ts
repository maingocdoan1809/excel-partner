import type { HostAdapter, RangePlace } from "../../host/types.js";
import { readWpsDocumentName, wpsApp, wpsPaneDocument } from "../api.js";
import { SHARED_TOOLS, wpsToolRunner, type Handler } from "../tool-runner.js";
import { formatRange } from "./format.js";
import { findSheet, workbook, worksheets } from "./model.js";
import { getSelection, getSelectionLabel, getSheets, readRange, searchData } from "./read.js";
import { setCells } from "./cells.js";
import { manageNames, pageLayout, resizeRange, sheetView } from "./layout.js";
import { analyzeRange, checkFormulaConsistency, findErrors, getCellRanges, traceFormula } from "./inspect.js";
import { insertImage, insertSheetsFromFile, readRangeImage } from "./media.js";
import { getObjects, modifyChart, modifyPivotTable, modifyTable } from "./objects.js";
import { findReplace } from "./replace.js";
import { addConnector, addLine, addShape, deleteShapes, listShapes, updateShape, validateFlowchart } from "./shapes.js";
import { conditionalFormat, dataValidation } from "./rules.js";
import { filterRange, insertRows, manageSheet, mergeRange, modifyStructure, sortRange } from "./structure.js";
import { executeScript } from "./script.js";
import { recordTestResults } from "./testing.js";
import { clearRange, copyTo, setFormula, writeRange } from "./write.js";

/** The tools WPS Spreadsheets runs, by name. The names and arguments are the Office tools': the model sees one catalog. */
const READ_TOOLS: Record<string, Handler> = {
  get_selection: getSelection,
  get_sheets: getSheets,
  read_range: readRange,
  search_data: searchData,
  get_objects: getObjects,
  read_range_image: readRangeImage,
  list_shapes: listShapes,
  validate_flowchart: validateFlowchart,
  get_cell_ranges: getCellRanges,
  analyze_range: analyzeRange,
  trace_formula: traceFormula,
  find_errors: findErrors,
  check_formula_consistency: checkFormulaConsistency,
  ...SHARED_TOOLS,
};

/** Tools that change the workbook; the task pane lists their results as changes. */
const WRITE_TOOLS: Record<string, Handler> = {
  write_range: writeRange,
  set_formula: setFormula,
  find_replace: findReplace,
  format_range: formatRange,
  clear_range: clearRange,
  copy_to: copyTo,
  insert_rows: insertRows,
  modify_structure: modifyStructure,
  manage_sheet: manageSheet,
  merge_range: mergeRange,
  sort_range: sortRange,
  filter_range: filterRange,
  set_cells: setCells,
  resize_range: resizeRange,
  conditional_format: conditionalFormat,
  data_validation: dataValidation,
  manage_names: manageNames,
  page_layout: pageLayout,
  sheet_view: sheetView,
  modify_chart: modifyChart,
  modify_table: modifyTable,
  record_test_results: recordTestResults,
  execute_office_js: executeScript,
  insert_image: insertImage,
  insert_sheets_from_file: insertSheetsFromFile,
  modify_pivot_table: modifyPivotTable,
  add_shape: addShape,
  update_shape: updateShape,
  delete_shapes: deleteShapes,
  add_line: addLine,
  add_connector: addConnector,
};

const TOOLS: Record<string, Handler> = { ...READ_TOOLS, ...WRITE_TOOLS };

async function selectRange(target: RangePlace): Promise<void> {
  if (!wpsPaneDocument.isActive("excel")) workbook()?.Activate();
  if (!wpsPaneDocument.isActive("excel")) throw new Error("Activate this workbook in WPS to select a range.");
  if (target.sheet) {
    const sheet = findSheet(target.sheet);
    if (!sheet) throw new Error(`There is no sheet named "${target.sheet}" in this workbook.`);
    sheet.Activate();
  }
  wpsApp().ActiveSheet.Range(target.address).Select();
}

export const wpsExcelHost: HostAdapter = {
  id: "excel",
  app: "WPS Spreadsheets",
  noun: "workbook",
  writeTools: new Set(Object.keys(WRITE_TOOLS)),
  tools: Object.keys(TOOLS),
  readsLocalFiles: true,
  execute: wpsToolRunner(TOOLS, undefined, "excel"),
  readName: () => readWpsDocumentName("excel"),
  readSelectionLabel: getSelectionLabel,
  hasSheets: true,
  readSheetNames: async () => worksheets().map((sheet) => String(sheet.Name)),
  selectRange,
};
