import { z } from "zod";
import type { RuntimeId } from "./host.js";
import { PptToolInputSchemas } from "./tools-ppt.js";
import { WordToolInputSchemas } from "./tools-word.js";
import {
  ClearRangeInputSchema,
  FormatRangeInputSchema,
  GetSelectionInputSchema,
  GetSheetsInputSchema,
  InsertRowsInputSchema,
  ModifyStructureInputSchema,
  ReadRangeInputSchema,
  SearchDataInputSchema,
  SetFormulaInputSchema,
  WriteRangeInputSchema,
  AddShapeInputSchema,
  AddConnectorInputSchema,
  DeleteShapesInputSchema,
  ListShapesInputSchema,
  ValidateFlowchartInputSchema,
  UpdateShapeInputSchema,
} from "./tools.js";
import {
  AddLineInputSchema,
  CheckFormulaConsistencyInputSchema,
  CreateArtifactInputSchema,
  FindReplaceInputSchema,
  ConditionalFormatInputSchema,
  CopyToInputSchema,
  DataValidationInputSchema,
  ExecuteOfficeJsInputSchema,
  FilterRangeInputSchema,
  FindErrorsInputSchema,
  GetCellRangesInputSchema,
  GetObjectsInputSchema,
  InsertImageInputSchema,
  InsertSheetsFromFileInputSchema,
  ListConnectedFilesInputSchema,
  ReadConnectedFileInputSchema,
  SendToConnectedFileInputSchema,
  ListReferenceFilesInputSchema,
  ListSkillsInputSchema,
  GetToolDefinitionInputSchema,
  AnalyzeRangeInputSchema,
  BatchInputSchema,
  TraceFormulaInputSchema,
  SaveSkillInputSchema,
  UpdateSkillInputSchema,
  ReadWorkbookFileInputSchema,
  ReadAttachedImageInputSchema,
  ReadAttachedFileInputSchema,
  ReadDocumentFileInputSchema,
  ReadSkillInputSchema,
  RunSkillScriptInputSchema,
  RunPythonInputSchema,
  ManageNamesInputSchema,
  ManageSheetInputSchema,
  MergeRangeInputSchema,
  ModifyChartInputSchema,
  ModifyPivotTableInputSchema,
  ModifyTableInputSchema,
  PageLayoutInputSchema,
  SheetViewInputSchema,
  ReadRangeImageInputSchema,
  ResizeRangeInputSchema,
  SetCellsInputSchema,
  SortRangeInputSchema,
} from "./tools-advanced.js";
import {
  DeleteSiteKnowledgeInputSchema,
  ListTestSessionsInputSchema,
  OpenTestBrowserInputSchema,
  ReadSiteKnowledgeInputSchema,
  RecordTestResultsInputSchema,
  SaveSiteKnowledgeInputSchema,
  SaveTestScriptInputSchema,
  FinishTestRunInputSchema,
} from "./tools-testing.js";

/** The Excel catalog: every tool an Excel session can use, with its input schema. */
export const ExcelToolInputSchemas = {
  // read
  get_selection: GetSelectionInputSchema,
  get_sheets: GetSheetsInputSchema,
  read_range: ReadRangeInputSchema,
  get_cell_ranges: GetCellRangesInputSchema,
  search_data: SearchDataInputSchema,
  analyze_range: AnalyzeRangeInputSchema,
  batch: BatchInputSchema,
  trace_formula: TraceFormulaInputSchema,
  find_errors: FindErrorsInputSchema,
  check_formula_consistency: CheckFormulaConsistencyInputSchema,
  read_range_image: ReadRangeImageInputSchema,
  get_objects: GetObjectsInputSchema,
  list_shapes: ListShapesInputSchema,
  validate_flowchart: ValidateFlowchartInputSchema,
  // cells
  write_range: WriteRangeInputSchema,
  set_cells: SetCellsInputSchema,
  set_formula: SetFormulaInputSchema,
  find_replace: FindReplaceInputSchema,
  copy_to: CopyToInputSchema,
  format_range: FormatRangeInputSchema,
  clear_range: ClearRangeInputSchema,
  resize_range: ResizeRangeInputSchema,
  merge_range: MergeRangeInputSchema,
  sort_range: SortRangeInputSchema,
  filter_range: FilterRangeInputSchema,
  conditional_format: ConditionalFormatInputSchema,
  data_validation: DataValidationInputSchema,
  // structure
  insert_rows: InsertRowsInputSchema,
  modify_structure: ModifyStructureInputSchema,
  manage_sheet: ManageSheetInputSchema,
  manage_names: ManageNamesInputSchema,
  page_layout: PageLayoutInputSchema,
  sheet_view: SheetViewInputSchema,
  // objects
  modify_chart: ModifyChartInputSchema,
  modify_pivot_table: ModifyPivotTableInputSchema,
  modify_table: ModifyTableInputSchema,
  // drawing
  add_shape: AddShapeInputSchema,
  add_connector: AddConnectorInputSchema,
  add_line: AddLineInputSchema,
  update_shape: UpdateShapeInputSchema,
  delete_shapes: DeleteShapesInputSchema,
  // pictures: the bridge reads the source, the pane puts it in the open file (every host)
  insert_image: InsertImageInputSchema,
  // skills (answered by the bridge itself)
  list_skills: ListSkillsInputSchema,
  get_tool_definition: GetToolDefinitionInputSchema,
  save_skill: SaveSkillInputSchema,
  update_skill: UpdateSkillInputSchema,
  read_skill: ReadSkillInputSchema,
  run_skill_script: RunSkillScriptInputSchema,
  run_python: RunPythonInputSchema,
  // shown to the user as a preview card in the task pane
  create_artifact: CreateArtifactInputSchema,
  // reference files: read-only, inside folders the user configured
  list_reference_files: ListReferenceFilesInputSchema,
  read_workbook_file: ReadWorkbookFileInputSchema,
  read_attached_image: ReadAttachedImageInputSchema,
  read_attached_file: ReadAttachedFileInputSchema,
  read_document_file: ReadDocumentFileInputSchema,
  insert_sheets_from_file: InsertSheetsFromFileInputSchema,
  // other workbooks open in Excel with this add-in: listed and read (never written) by the bridge
  list_connected_files: ListConnectedFilesInputSchema,
  read_connected_file: ReadConnectedFileInputSchema,
  send_to_connected_file: SendToConnectedFileInputSchema,
  playwright_browser: z.object({ tool: z.string().regex(/^(list_tools|browser_[a-z_]+)$/), arguments: z.record(z.unknown()).default({}) }),
  // testing from a sheet: the browser is opened by the bridge, results are written by the task pane
  list_test_sessions: ListTestSessionsInputSchema,
  read_site_knowledge: ReadSiteKnowledgeInputSchema,
  save_site_knowledge: SaveSiteKnowledgeInputSchema,
  delete_site_knowledge: DeleteSiteKnowledgeInputSchema,
  open_test_browser: OpenTestBrowserInputSchema,
  record_test_results: RecordTestResultsInputSchema,
  save_test_script: SaveTestScriptInputSchema,
  finish_test_run: FinishTestRunInputSchema,
  // opt-in escape hatch
  execute_office_js: ExecuteOfficeJsInputSchema,
} as const satisfies Record<string, z.ZodTypeAny>;

export type ExcelToolName = keyof typeof ExcelToolInputSchemas;
export const EXCEL_TOOL_NAMES = Object.keys(ExcelToolInputSchemas) as ExcelToolName[];

/** Every tool of every host (Excel, Word, PowerPoint). Names are unique across hosts. */
export const ToolInputSchemas = { ...ExcelToolInputSchemas, ...WordToolInputSchemas, ...PptToolInputSchemas } as const;
export type ToolName = keyof typeof ToolInputSchemas;
export const ALL_TOOL_NAMES = Object.keys(ToolInputSchemas) as ToolName[];

/** Tools the bridge answers itself instead of forwarding to the task pane. */
export const SERVER_TOOLS: readonly ExcelToolName[] = ["playwright_browser", "get_tool_definition", "batch", "list_skills", "read_skill", "save_skill", "update_skill", "run_skill_script", "run_python", "list_reference_files", "read_workbook_file", "read_attached_image", "read_attached_file", "read_document_file", "list_connected_files", "read_connected_file", "send_to_connected_file", "list_test_sessions", "open_test_browser", "read_site_knowledge", "save_site_knowledge", "delete_site_knowledge", "save_test_script", "finish_test_run"];

/** Tools that need the user to have switched on the browser (Playwright) in Tools. */
export const BROWSER_TOOLS: readonly ExcelToolName[] = ["playwright_browser", "list_test_sessions", "open_test_browser", "save_test_script", "finish_test_run"];

/**
 * Tools of testing a web system from a test-case sheet. They only make sense with the browser, so they come with it: every tool
 * offered to a model is part of what it reads before each answer, and most conversations never use these.
 */
export const WEB_TESTING_TOOLS: readonly ExcelToolName[] = ["record_test_results", "read_site_knowledge", "save_site_knowledge", "delete_site_knowledge"];

/** Tools for work across files. They only make sense while another file is open, so they are offered only then. */
export const CONNECTED_FILE_TOOLS: readonly ExcelToolName[] = ["list_connected_files", "read_connected_file", "send_to_connected_file"];

/** Tools controlled by allowOfficeJs (enabled by default; BRIDGE_ALLOW_OFFICE_JS=0 disables them). */
export const OPT_IN_TOOLS: readonly ToolName[] = ["execute_office_js", "edit_slide_xml"];

/** What a session offers beyond the tools every conversation has: each is switched on by the user (web search, browser) or by the situation (another file open). */
export interface ToolGroups {
  webSearch?: boolean; playwright?: boolean; connectedFiles?: boolean;
  /** Set by the bridge from its `toolSchemas` setting: most tools carry a summary only and `get_tool_definition` gives the schema. */
  lazySchemas?: boolean;
  /** What the pane can execute (its `clientInfo.tools`). Absent: everything the host has. Tools the bridge answers itself are never filtered. */
  paneTools?: readonly string[];
  /** The runtime the pane runs in, when it is not Office.js: a tool the two runtimes run differently is described for the one in use. */
  runtime?: RuntimeId;
}

/** The groups a provider's MCP process was started with (the bridge passes them as environment variables). */
export function toolGroupsFromEnv(env: Record<string, string | undefined>): ToolGroups {
  return {
    webSearch: env.EXCEL_WEB_SEARCH === "1", playwright: env.EXCEL_PLAYWRIGHT === "1", connectedFiles: env.EXCEL_CONNECTED_FILES === "1",
    lazySchemas: env.EXCEL_TOOL_SCHEMAS === "lazy",
    ...(env.EXCEL_RUNTIME === "wps" ? { runtime: "wps" as const } : {}),
    ...paneToolsFromEnv(env),
  };
}

/** `EXCEL_PANE_TOOLS` is a JSON list, so an empty list (a pane with no tools) is told apart from the variable being absent (no limit). */
export function encodePaneTools(tools: readonly string[]): string {
  return JSON.stringify(tools);
}

function paneToolsFromEnv(env: Record<string, string | undefined>): Pick<ToolGroups, "paneTools"> {
  if (env.EXCEL_PANE_TOOLS === undefined) return {};
  try {
    const parsed: unknown = JSON.parse(env.EXCEL_PANE_TOOLS);
    return Array.isArray(parsed) && parsed.every((name) => typeof name === "string") ? { paneTools: parsed as string[] } : {};
  } catch {
    return {};
  }
}

/** Whether the tool is offered given the groups that are on. */
export function toolInGroups(name: string, groups: ToolGroups): boolean {
  if (name === "get_tool_definition") return groups.lazySchemas === true;
  if (groups.paneTools && !(SERVER_TOOLS as readonly string[]).includes(name) && !groups.paneTools.includes(name)) return false;
  if ((BROWSER_TOOLS as readonly string[]).includes(name) || (WEB_TESTING_TOOLS as readonly string[]).includes(name)) return groups.playwright === true;
  if ((CONNECTED_FILE_TOOLS as readonly string[]).includes(name)) return groups.connectedFiles === true;
  return true;
}

/** Excel tool names a session exposes, given whether the opt-in tools are enabled. */
export function exposedToolNames(allowOptIn: boolean, capabilities: ToolGroups = {}): ExcelToolName[] {
  return EXCEL_TOOL_NAMES.filter((name) => (allowOptIn || !(OPT_IN_TOOLS as readonly string[]).includes(name))
    && toolInGroups(name, capabilities));
}

export function isExcelToolName(name: string): name is ExcelToolName {
  return (EXCEL_TOOL_NAMES as readonly string[]).includes(name);
}

/** Whether `name` is a tool of any host. */
export function isKnownToolName(name: string): name is ToolName {
  return Object.prototype.hasOwnProperty.call(ToolInputSchemas, name);
}

/** Parse and validate tool arguments, returning a typed result or a Zod error. */
export function parseToolInput<T extends ToolName>(tool: T, args: unknown): z.infer<(typeof ToolInputSchemas)[T]> {
  const schema = ToolInputSchemas[tool] as z.ZodTypeAny;
  let input: unknown = args ?? {};
  // Some provider CLIs hand over array/object/boolean/number arguments as JSON text when the advertised schema is open
  // (lazy tool lists). Where the schema wanted a non-string and got a string, read the text as JSON and validate again.
  for (let attempt = 0; attempt < 6; attempt++) {
    const result = schema.safeParse(input);
    if (result.success) return result.data as z.infer<(typeof ToolInputSchemas)[T]>;
    const fixed = decodeStringifiedArguments(input, result.error.issues);
    if (!fixed) throw result.error;
    input = fixed;
  }
  return schema.parse(input) as z.infer<(typeof ToolInputSchemas)[T]>;
}

function decodeStringifiedArguments(input: unknown, issues: readonly z.ZodIssue[]): unknown | null {
  const box = { value: structuredClone(input) as unknown };
  const root = box.value;
  let changed = false;
  for (const issue of issues) {
    if (issue.code !== "invalid_type" || issue.received !== "string") continue;
    if (issue.path.length === 0) { // the whole argument object arrived as text
      const decoded = typeof box.value === "string" ? decodeText(box.value.trim(), issue.expected) : undefined;
      if (decoded !== undefined) return decoded;
      continue;
    }
    let holder: unknown = root;
    for (const key of issue.path.slice(0, -1)) holder = (holder as Record<string | number, unknown> | undefined)?.[key];
    const last = issue.path[issue.path.length - 1];
    if (last === undefined || holder === null || typeof holder !== "object") continue;
    const slot = holder as Record<string | number, unknown>;
    const text = slot[last];
    if (typeof text !== "string") continue;
    const decoded = decodeText(text.trim(), issue.expected);
    if (decoded !== undefined) { slot[last] = decoded; changed = true; }
  }
  return changed ? root : null;
}

function decodeText(text: string, expected: string): unknown {
  if (expected === "boolean") return text === "true" ? true : text === "false" ? false : undefined;
  if (expected === "number" || expected === "integer") return text !== "" && Number.isFinite(Number(text)) ? Number(text) : undefined;
  if (expected !== "array" && expected !== "object") return undefined;
  try {
    const value: unknown = JSON.parse(text);
    return expected === "array" ? (Array.isArray(value) ? value : undefined) : value !== null && typeof value === "object" && !Array.isArray(value) ? value : undefined;
  } catch { return undefined; }
}
