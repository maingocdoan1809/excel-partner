import { EIGHT_SITE_SHAPES, FOUR_SITE_SHAPES } from "../../protocol/src/index.js";

export interface JsonSchema {
  type?: string | string[];
  description?: string;
  properties?: Record<string, JsonSchema>;
  items?: JsonSchema;
  required?: string[];
  enum?: string[];
  default?: unknown;
  minimum?: number;
  maximum?: number;
  additionalProperties?: boolean | JsonSchema;
  minItems?: number;
  pattern?: string;
}

export interface ToolDefinition {
  name: string;
  title: string;
  description: string;
  inputSchema: JsonSchema;
  annotations: {
    readOnlyHint: boolean;
    destructiveHint: boolean;
    idempotentHint: boolean;
  };
}

const sheetRef: JsonSchema = {
  type: "object",
  description: "Target sheet. Prefer `name`; `id` survives renames.",
  properties: {
    name: { type: "string", description: "Sheet display name." },
    id: { type: "string", description: "Office.js sheet id." },
  },
  additionalProperties: false,
};

const cellValue: JsonSchema = {
  type: ["string", "number", "boolean", "null"],
  description: "A single cell value.",
};

const color: JsonSchema = { type: "string", pattern: "^#[0-9A-Fa-f]{6}$" };

/**
 * JSON Schemas advertised to MCP clients. Kept hand-written (draft-07 subset)
 * so the tool surface is explicit and independent of the SDK's zod bridge;
 * runtime validation still uses the shared zod schemas in `protocol`.
 */
const READ = { readOnlyHint: true, destructiveHint: false, idempotentHint: true } as const;
const WRITE = { readOnlyHint: false, destructiveHint: true, idempotentHint: false } as const;

const overwriteFlag: JsonSchema = {
  type: "boolean",
  default: false,
  description:
    "Writing over non-empty cells fails unless this is true. Leave it unset on the first attempt; " +
    "set it only after the user confirmed the overwrite or explicitly asked to replace data.",
};

const rangeAddress: JsonSchema = {
  type: "string",
  description: "A1 address, e.g. `A1` or `B2:D10`.",
};

/**
 * JSON Schemas advertised to MCP clients. Kept hand-written (draft-07 subset)
 * so the tool surface is explicit and independent of the SDK's zod bridge;
 * runtime validation still uses the shared zod schemas in `protocol`
 * (`tests/protocol.test.ts` checks the two stay in sync).
 */
const shapeTypes = [...FOUR_SITE_SHAPES, ...EIGHT_SITE_SHAPES, "TextBox"];

const shapeStyle: Record<string, JsonSchema> = {
  fillColor: color,
  lineColor: { type: "string", description: "Outline colour `#RRGGBB`, or `none` for no outline." },
  lineWeight: { type: "number", minimum: 0.25, maximum: 20, description: "Points. Excel only takes whole points; fractions are rounded (min 1)." },
  fontColor: color,
  fontSize: { type: "number", minimum: 1, maximum: 409 },
  fontName: { type: "string", description: "Font family, e.g. Arial." },
  bold: { type: "boolean" },
  horizontalAlignment: { type: "string", enum: ["Left", "Center", "Right"] },
};

const shapePlacement: Record<string, JsonSchema> = {
  anchor: {
    type: "string",
    description:
      "Cell range the shape covers, e.g. `M10:M11` (preferred: keeps shapes on the sheet grid). " +
      "Alternatively give all of left/top/width/height in points.",
  },
  left: { type: "number" },
  top: { type: "number" },
  width: { type: "number" },
  height: { type: "number" },
};

export const TOOL_DEFINITIONS: ToolDefinition[] = [
  {
    name: "get_selection",
    title: "Get selection",
    description:
      "READ. Current cell range with values/headers, or activeShape with ID, name, text and connector endpoints (ExcelApi 1.19+). On Windows, selectedShapes lists the full native selection when selectedShapesStatus=complete; use names for Office.js tools, as nativeId is a COM ID. If unavailable, activeShape identifies only one object. " +
      "Call this first to understand what the user is pointing at. " +
      "POINTING AT CELLS: when your reply mentions cells, write each as a link that names its sheet, [C5](cell:?sheet=Sheet2&range=C5) (a space in a name is %20): one click opens exactly that sheet and range. " +
      "The result of a tool that works on a range carries a ready-made `link`: paste it as it is. A bare C5 is not linked when the reply also names a sheet, because the page does not guess.",
    inputSchema: { type: "object", properties: {}, additionalProperties: false },
    annotations: READ,
  },
  {
    name: "get_sheets",
    title: "List sheets",
    description: "READ. Every worksheet with visibility, used range and its Excel Tables (name and range).",
    inputSchema: { type: "object", properties: {}, additionalProperties: false },
    annotations: READ,
  },
  {
    name: "read_range",
    title: "Read range",
    description:
      "READ. Values of an A1 range, with bold, underline, strike-through and colours in `styles`. Optionally formulas and displayed text. Use format `csv` for large ranges: " +
      "it is much more compact than the default 2D array. Page big ranges with maxRows / offset. " +
      "The result has a `link` for the range: paste it when you point the user at those cells.",
    inputSchema: {
      type: "object",
      properties: {
        sheet: sheetRef,
        address: rangeAddress,
        includeFormulas: { type: "boolean", default: false },
        includeText: {
          type: "boolean",
          default: false,
          description: "Also return the text as displayed (dates, %, currency), parallel to `values`. Values alone show dates as serial numbers.",
        },
        includeStyles: {
          type: "boolean",
          default: true,
          description: "Also return `styles`: bold, italic, underline, strike-through, font colour and fill colour, grouped by identical ranges (A1 -> style). Cells with none of these are left out. Turn it off for plain values.",
        },
        format: { type: "string", enum: ["grid", "csv"], default: "grid" },
        maxRows: { type: "integer", minimum: 1, maximum: 20000 },
        offset: { type: "integer", minimum: 0, default: 0 },
      },
      required: ["address"],
      additionalProperties: false,
    },
    annotations: READ,
  },
  {
    name: "search_data",
    title: "Search data",
    description:
      "READ. Find cells containing text across all visible sheets (or one sheet/range), optionally as a regular expression " +
      "and optionally inside formulas (matchFormulas). Returns cell addresses (and the formula of formula cells) to follow up " +
      "with read_range. Page with `offset` / `nextOffset`.",
    inputSchema: {
      type: "object",
      properties: {
        sheet: sheetRef,
        address: { ...rangeAddress, description: "Optional A1 range limiting the search (needs `sheet`)." },
        searchTerm: { type: "string" },
        matchCase: { type: "boolean", default: false },
        wholeCell: { type: "boolean", default: false },
        matchFormulas: {
          type: "boolean",
          default: false,
          description: "Search the formula text of formula cells (e.g. every cell referencing `Sales!`) instead of their values.",
        },
        useRegex: { type: "boolean", default: false, description: "Treat searchTerm as a JavaScript regular expression." },
        limit: { type: "integer", minimum: 1, maximum: 500, default: 50 },
        offset: { type: "integer", minimum: 0, default: 0 },
      },
      required: ["searchTerm"],
      additionalProperties: false,
    },
    annotations: READ,
  },
  {
    name: "write_range",
    title: "Write values",
    description:
      "WRITE. Write a 2D array of values (strings starting with `=` become formulas). `address` must be a " +
      "single cell or exactly match the size of `values`; with mode `top_left` it is only the anchor. " +
      "Refuses to overwrite non-empty cells unless allowOverwrite is true. `notes` attaches cell notes " +
      "(e.g. a data source) in the same call. The result has a `link` for the range written: paste it when you tell the user where.",
    inputSchema: {
      type: "object",
      properties: {
        sheet: sheetRef,
        address: rangeAddress,
        values: {
          type: "array",
          minItems: 1,
          items: { type: "array", minItems: 1, items: cellValue },
        },
        mode: { type: "string", enum: ["values", "top_left"], default: "values" },
        allowOverwrite: overwriteFlag,
        notes: {
          type: "object",
          description: "Map of cell address to note text, e.g. {\"B2\": \"Source: ...\"}.",
          additionalProperties: { type: "string" },
        },
      },
      required: ["address", "values"],
      additionalProperties: false,
    },
    annotations: WRITE,
  },
  {
    name: "set_formula",
    title: "Set formula",
    description:
      "WRITE. Set a formula in A1 notation. It is written to the top-left cell of `address` and filled " +
      "across the rest of the range, adjusting relative references (e.g. address `D2:D100`, formula " +
      "`B2*C2`). Refuses to overwrite non-empty cells unless allowOverwrite is true.",
    inputSchema: {
      type: "object",
      properties: {
        sheet: sheetRef,
        address: rangeAddress,
        formula: { type: "string", description: "Formula with or without a leading `=`, e.g. `SUM(A1:A3)`." },
        language: { type: "string", enum: ["A1"], default: "A1" },
        allowOverwrite: overwriteFlag,
      },
      required: ["address", "formula"],
      additionalProperties: false,
    },
    annotations: WRITE,
  },
  {
    name: "format_range",
    title: "Format range",
    description:
      "WRITE. Apply formatting (font, fill, number format, alignment, borders, column width / row height, " +
      "autofit) to a range. Only the listed properties change.",
    inputSchema: {
      type: "object",
      properties: {
        sheet: sheetRef,
        address: rangeAddress,
        format: {
          type: "object",
          properties: {
            bold: { type: "boolean" },
            italic: { type: "boolean" },
            underline: { type: "boolean" },
            fontSize: { type: "number", minimum: 1, maximum: 409 },
            fontColor: color,
            fillColor: color,
            numberFormat: { type: "string", description: "e.g. `#,##0.00`, `0%`, `yyyy-mm-dd`." },
            horizontalAlignment: { type: "string", enum: ["Left", "Center", "Right", "Justify", "General"] },
            verticalAlignment: { type: "string", enum: ["Top", "Center", "Bottom"] },
            wrapText: { type: "boolean" },
            columnWidth: { type: "number" },
            rowHeight: { type: "number" },
            borders: { type: "string", enum: ["all", "outline", "none"] },
            autofitColumns: { type: "boolean" },
          },
          additionalProperties: false,
        },
      },
      required: ["address", "format"],
      additionalProperties: false,
    },
    annotations: WRITE,
  },
  {
    name: "clear_range",
    title: "Clear range",
    description:
      "WRITE. Clear cells. Default `contents` removes values/formulas and keeps formatting; `formats` " +
      "removes only formatting; `all` removes both. Accepts `A1:C10`, whole columns `D:D` and rows `3:3`. " +
      "Only use when the user asked to delete or clear data.",
    inputSchema: {
      type: "object",
      properties: {
        sheet: sheetRef,
        address: { type: "string", description: "A1 range, `D:D` or `3:3`." },
        clearType: { type: "string", enum: ["contents", "formats", "all"], default: "contents" },
      },
      required: ["address"],
      additionalProperties: false,
    },
    annotations: WRITE,
  },
  {
    name: "insert_rows",
    title: "Insert rows",
    description: "WRITE. Insert `count` (1-1000) blank rows above or below the row named by `at` (a row number or cell reference such as `5` or `A5`; whole rows, not a range). `position` is `above` (default) or `below`.",
    inputSchema: {
      type: "object",
      properties: {
        sheet: sheetRef,
        at: { type: "string", description: "Row reference like `5` or `A5`." },
        count: { type: "integer", minimum: 1, maximum: 1000 },
        position: { type: "string", enum: ["above", "below"], default: "above" },
      },
      required: ["at", "count"],
      additionalProperties: false,
    },
    annotations: WRITE,
  },
  {
    name: "modify_structure",
    title: "Modify sheet structure",
    description:
      "WRITE. insert/delete/hide/unhide/group/ungroup rows or columns starting at `reference` (row number like `5` or " +
      "column letters like `C`), freeze the first `count` rows/columns, unfreeze, or collapse/expand grouped " +
      "rows/columns with show_levels (count = outline level to show). Prefer GROUPING over hiding unless the user asks " +
      "to hide: groups show a +/- toggle. Deleting removes data; only do it when the user asked.",
    inputSchema: {
      type: "object",
      properties: {
        sheet: sheetRef,
        operation: { type: "string", enum: ["insert", "delete", "hide", "unhide", "freeze", "unfreeze", "group", "ungroup", "show_levels"] },
        dimension: { type: "string", enum: ["rows", "columns"], description: "Required except for unfreeze." },
        reference: { type: "string", description: "Row number or column letters; not used by freeze/unfreeze." },
        count: { type: "integer", minimum: 1, maximum: 1000, default: 1 },
        position: { type: "string", enum: ["before", "after"], default: "before", description: "For insert." },
      },
      required: ["operation"],
      additionalProperties: false,
    },
    annotations: WRITE,
  },
  {
    name: "list_shapes",
    title: "List shapes",
    description:
      "READ. Paginated shapes including nested group children, IDs, text, geometry and actual connector endpoints/arrow direction. " +
      "Includes structural validation clues (unattached lines, self connections, isolated nodes). Follow nextOffset until hasMore=false to inspect a whole flow. " +
      "Business logic and visual layout require requirements and image review; structural clues are not a pass/fail verdict.",
    inputSchema: { type: "object", properties: {
      sheet: sheetRef,
      offset: { type: "integer", minimum: 0, default: 0 },
      limit: { type: "integer", minimum: 1, maximum: 1000, default: 200 },
    }, additionalProperties: false },
    annotations: READ,
  },
  {
    name: "validate_flowchart",
    title: "Validate flowchart",
    description:
      "READ. Validate connected shapes on a sheet: disconnected nodes, unattached connectors, overlapping node bounds, " +
      "straight connector crossings, collinear overlaps and lines through unrelated shape bounds. Returns affected names/IDs and coordinates. " +
      "Elbow/curve routes and unsupported connection sites need visual review because Office.js does not expose their full path. " +
      "Does not reroute or modify shapes. After requested fixes, call again; never treat incomplete geometry checks as proof of a clean diagram.",
    inputSchema: { type: "object", properties: {
      sheet: sheetRef,
      maxShapes: { type: "integer", minimum: 1, maximum: 1000, default: 1000 },
    }, additionalProperties: false },
    annotations: READ,
  },
  {
    name: "add_shape",
    title: "Add shape",
    description:
      "WRITE. Draw a real Excel shape (rectangle, diamond/decision, terminator, input/output, ellipse, text " +
      "box ...) with optional text and style. Give it a unique `name` so add_connector can link it. Place " +
      "it over a cell range with `anchor` (e.g. flowchart column M, one or two rows per step).",
    inputSchema: {
      type: "object",
      properties: {
        sheet: sheetRef,
        name: { type: "string", description: "Unique shape name on the sheet, e.g. `step_1`." },
        type: {
          type: "string",
          enum: shapeTypes,
          description:
            "Flowchart: FlowChartTerminator (start/end), FlowChartProcess, FlowChartDecision, " +
            "FlowChartInputOutput, FlowChartPredefinedProcess, FlowChartDocument, FlowChartConnector. " +
            "General: Rectangle, RoundRectangle, Diamond, Ellipse, TextBox.",
        },
        text: { type: "string" },
        ...shapePlacement,
        ...shapeStyle,
      },
      required: ["type"],
      additionalProperties: false,
    },
    annotations: WRITE,
  },
  {
    name: "add_connector",
    title: "Connect shapes",
    description:
      "WRITE. Draw a connector (arrow) that stays attached to two named shapes when they move. Sides " +
      "default to `auto` (the facing edges). Use `fromSide: right` etc. for decision branches. For label " +
      "text such as Yes/No, add a small TextBox next to the line.",
    inputSchema: {
      type: "object",
      properties: {
        sheet: sheetRef,
        name: { type: "string" },
        from: { type: "string", description: "Name of the source shape." },
        to: { type: "string", description: "Name of the target shape." },
        fromSide: { type: "string", enum: ["auto", "top", "bottom", "left", "right"], default: "auto" },
        toSide: { type: "string", enum: ["auto", "top", "bottom", "left", "right"], default: "auto" },
        fromSite: { type: "integer", minimum: 0, description: "Raw connection-site index; overrides fromSide." },
        toSite: { type: "integer", minimum: 0, description: "Raw connection-site index; overrides toSide." },
        connectorType: { type: "string", enum: ["Straight", "Elbow", "Curve"], default: "Elbow" },
        arrow: { type: "string", enum: ["end", "both", "none", "diamond"], default: "end" },
        dash: { type: "string", enum: ["solid", "dash", "longDash", "dashDot", "dashDotDot", "dot"], default: "solid" },
        color,
        weight: { type: "number", minimum: 0.25, maximum: 20, description: "Points; rounded to whole points (min 1)." },
      },
      required: ["from", "to"],
      additionalProperties: false,
    },
    annotations: WRITE,
  },
  {
    name: "update_shape",
    title: "Update shape",
    description:
      "WRITE. Change an existing shape by exact name, including inside nested groups: text, position/size, colours, font, or rename it. For the selected shape, use its name and sheet:{name: selection.sheet}; native COM IDs are not names. Only the " +
      "properties you pass change; connectors follow a moved shape.",
    inputSchema: {
      type: "object",
      properties: {
        sheet: sheetRef,
        name: { type: "string" },
        newName: { type: "string" },
        text: { type: "string" },
        ...shapePlacement,
        ...shapeStyle,
      },
      required: ["name"],
      additionalProperties: false,
    },
    annotations: WRITE,
  },
  {
    name: "delete_shapes",
    title: "Delete shapes",
    description: "WRITE. Delete shapes or connectors by name. Only when the user asked to remove them.",
    inputSchema: {
      type: "object",
      properties: {
        sheet: sheetRef,
        names: { type: "array", minItems: 1, items: { type: "string" } },
      },
      required: ["names"],
      additionalProperties: false,
    },
    annotations: WRITE,
  },
];

import { ADVANCED_TOOL_DEFINITIONS } from "./tool-definitions-advanced.js";
import { PPT_TOOL_DEFINITIONS } from "./tool-definitions-ppt.js";
import { WORD_TOOL_DEFINITIONS } from "./tool-definitions-word.js";

/** Every tool definition of every host: the hand-written Excel core set, the generated advanced set, then Word and PowerPoint. */
export const ALL_TOOL_DEFINITIONS: ToolDefinition[] = [...TOOL_DEFINITIONS, ...ADVANCED_TOOL_DEFINITIONS, ...WORD_TOOL_DEFINITIONS, ...PPT_TOOL_DEFINITIONS];
