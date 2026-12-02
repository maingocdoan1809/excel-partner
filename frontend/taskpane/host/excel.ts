import { SHARED_WRITE_TOOLS, type ToolResult } from "../../../protocol/src/index.js";
import { recoverCalculationMode } from "../executor/bulk.js";
import { WRITE_TOOLS, executeTool } from "../executor/index.js";
import { getSelectionLabel } from "../executor/read.js";
import { watchShapeSelectionEvents } from "../executor/selection-events.js";
import { executeSharedTool } from "./shared.js";
import type { HostAdapter, RangePlace } from "./types.js";

async function readName(): Promise<string | null> {
  try {
    return await Excel.run(async (context) => {
      context.workbook.load("name");
      await context.sync();
      return context.workbook.name || null;
    });
  } catch { return null; }
}

async function readSheetNames(): Promise<string[]> {
  return Excel.run(async (context) => {
    const sheets = context.workbook.worksheets;
    sheets.load("items/name");
    await context.sync();
    return sheets.items.map((sheet) => sheet.name);
  });
}

async function selectRange(target: RangePlace): Promise<void> {
  await Excel.run(async (context) => {
    const sheet = target.sheet ? context.workbook.worksheets.getItemOrNullObject(target.sheet) : context.workbook.worksheets.getActiveWorksheet();
    if (target.sheet) {
      await context.sync();
      if ((sheet as Excel.Worksheet & { isNullObject?: boolean }).isNullObject) throw new Error(`There is no sheet named "${target.sheet}" in this workbook.`);
    }
    sheet.activate();
    sheet.getRange(target.address).select();
    await context.sync();
  });
}

export const excelHost: HostAdapter = {
  id: "excel",
  app: "Excel",
  noun: "workbook",
  writeTools: new Set<string>([...WRITE_TOOLS, ...SHARED_WRITE_TOOLS]),
  execute: async (tool, args): Promise<ToolResult> => (await executeSharedTool("excel", tool, args)) ?? executeTool(tool, args),
  readName,
  readSelectionLabel: getSelectionLabel,
  hasSheets: true,
  supportsTesting: true,
  readSheetNames,
  selectRange,
  watchShapeSelection: watchShapeSelectionEvents,
  recover: async () => { await recoverCalculationMode(); },
};
