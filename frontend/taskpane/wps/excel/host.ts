import type { CreateArtifactInput, ToolResult } from "../../../../protocol/src/index.js";
import { ToolFailure, toToolError } from "../../executor/common.js";
import type { HostAdapter, RangePlace } from "../../host/types.js";
import { wpsApp } from "../api.js";
import { formatRange } from "./format.js";
import { findSheet, workbook, worksheets } from "./model.js";
import { getSelection, getSelectionLabel, getSheets, readRange, searchData } from "./read.js";
import { findReplace } from "./replace.js";
import { filterRange, insertRows, manageSheet, mergeRange, modifyStructure, sortRange } from "./structure.js";
import { clearRange, copyTo, setFormula, writeRange } from "./write.js";

type Handler = (args: never) => Promise<unknown>;

/** The tools WPS Spreadsheets runs, by name. The names and arguments are the Office tools': the model sees one catalog. */
const READ_TOOLS: Record<string, Handler> = {
  get_selection: getSelection,
  get_sheets: getSheets,
  read_range: readRange,
  search_data: searchData,
  // The pane draws the preview card from the call itself; the tool only acknowledges it.
  create_artifact: async (input: CreateArtifactInput) => ({ filename: input.filename, characters: input.content.length, shown: true }),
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
};

const TOOLS: Record<string, Handler> = { ...READ_TOOLS, ...WRITE_TOOLS };

/** What WPS throws is a plain Error: say it was WPS that refused. */
function toolError(error: unknown) {
  return toToolError(error instanceof ToolFailure ? error : new ToolFailure("office_error", error instanceof Error ? error.message : String(error)));
}

async function execute(tool: string, args: unknown): Promise<ToolResult> {
  const handler = TOOLS[tool];
  if (!handler) return { ok: false, error: { code: "unknown_tool", message: `unknown tool '${tool}'` } };
  try {
    return { ok: true, data: await handler(args as never) };
  } catch (error) {
    return { ok: false, error: toolError(error) };
  }
}

async function selectRange(target: RangePlace): Promise<void> {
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
  execute,
  readName: async () => { try { return String(workbook().Name) || null; } catch { return null; } },
  readSelectionLabel: getSelectionLabel,
  hasSheets: true,
  readSheetNames: async () => worksheets().map((sheet) => String(sheet.Name)),
  selectRange,
};
