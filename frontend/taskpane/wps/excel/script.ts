import { wpsApp } from "../api.js";
import { scriptTool } from "../script.js";
import { workbook } from "./model.js";

/** `execute_office_js` in WPS Spreadsheets: the code sees `Application`, `workbook` and `sheet` (the active one). */
export const executeScript = scriptTool(["Application", "workbook", "sheet"], () => [wpsApp(), workbook(), wpsApp().ActiveSheet]);
