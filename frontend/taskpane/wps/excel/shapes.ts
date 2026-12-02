import {
  type AddConnectorInput,
  type AddLineInput,
  type AddShapeInput,
  type ConnectorSide,
  type DeleteShapesInput,
  type ListShapesInput,
  type ShapeInfo,
  type UpdateShapeInput,
  type ValidateFlowchartInput,
} from "../../../../protocol/src/index.js";
import { ToolFailure } from "../../executor/common.js";
import { flowchartReport, type FlowchartListing } from "../../executor/flowchart.js";
import { facingSide, siteFor, validateFlow } from "../../executor/shapes.js";
import { attempt, type WpsObject } from "../api.js";
import { AUTO_SHAPE, autoShapeName } from "../autoshape.js";
import { collection, itemsOf, rangeOf, sheetOf, toColor } from "./model.js";

const shapes = (sheet: WpsObject): WpsObject => collection(sheet, "Shapes");

type Side = Exclude<ConnectorSide, "auto">;
interface Box { left: number; top: number; width: number; height: number }
type Placement = Pick<AddShapeInput, "anchor" | "left" | "top" | "width" | "height">;
type Style = Pick<AddShapeInput, "fillColor" | "lineColor" | "lineWeight" | "fontColor" | "fontSize" | "fontName" | "bold" | "horizontalAlignment">;

/** Cells are inset a little so shapes drawn "over" a range do not touch the gridlines. */
const ANCHOR_INSET_PT = 2;
const MAX_GROUP_DEPTH = 32;

/** `MsoShapeType`. */
const SHAPE_TYPE = { comment: 4, group: 6, line: 9, picture: 13, textBox: 17, chart: 3 } as const;
const CONNECTOR_TYPE = { Straight: 1, Elbow: 2, Curve: 3 } as const;
const CONNECTOR_NAME: Record<number, string> = { 1: "Straight", 2: "Elbow", 3: "Curve" };
const DASH = { solid: 1, dash: 4, longDash: 7, dashDot: 5, dashDotDot: 6, dot: 3 } as const;
const ARROW_NAME: Record<number, string> = { 1: "None", 2: "Triangle", 3: "Open", 4: "Stealth", 5: "Diamond", 6: "Oval" };
const ARROW = { triangle: 2, diamond: 5 } as const;
const ALIGN = { Left: 1, Center: 2, Right: 3 } as const;
const LEGACY_ALIGN = { Left: -4131, Center: -4108, Right: -4152 } as const;

const round = (n: number) => Math.round(n * 100) / 100;
const suffix = () => Math.random().toString(36).slice(2, 7);

/** WPS may report no `Id` for a shape (it did in a live run: `undefined`); the name, which the tools keep unique, stands in for it. */
const idOf = (shape: WpsObject): string => {
  const id = attempt<unknown>(() => shape.Id, undefined);
  return id === undefined || id === null || id === "" ? String(shape.Name) : String(id);
};

function kindOf(shape: WpsObject): string {
  const type = Number(shape.Type);
  if (type === SHAPE_TYPE.group) return "Group";
  if (type === SHAPE_TYPE.textBox) return "TextBox";
  if (type === SHAPE_TYPE.picture) return "Image";
  if (type === SHAPE_TYPE.chart) return "Chart";
  if (type === SHAPE_TYPE.line || attempt(() => Boolean(shape.Connector), false)) return "Line";
  return autoShapeName(Number(attempt(() => shape.AutoShapeType, 0))) ?? `Shape${type}`;
}

/** Every shape of a sheet in preorder, groups opened up, each with the id of its group. */
function allShapes(sheet: WpsObject): Array<{ shape: WpsObject; parentGroupId?: string }> {
  const all: Array<{ shape: WpsObject; parentGroupId?: string }> = [];
  const scan = (list: WpsObject[], parentGroupId: string | undefined, depth: number): void => {
    if (depth > MAX_GROUP_DEPTH) throw new ToolFailure("invalid_arguments", `Shape groups exceed the supported nesting depth (${MAX_GROUP_DEPTH}).`);
    for (const shape of list) {
      if (Number(attempt(() => shape.Type, 0)) === SHAPE_TYPE.comment) continue; // a cell note is a shape in WPS; it is not one of the drawing
      all.push({ shape, ...(parentGroupId ? { parentGroupId } : {}) });
      if (kindOf(shape) === "Group") scan(itemsOf(shape, "GroupItems"), idOf(shape), depth + 1);
    }
  };
  scan(itemsOf(sheet, "Shapes"), undefined, 0);
  return all;
}

function findShape(sheet: WpsObject, name: string, role = "shape"): WpsObject {
  const all = allShapes(sheet);
  const matches = all.filter(({ shape }) => String(shape.Name) === name);
  if (matches.length > 1) throw new ToolFailure("invalid_arguments", `${role} '${name}' matches multiple shapes; identify its parent group with list_shapes before editing.`, { matches: matches.length });
  if (matches.length === 0) throw new ToolFailure("invalid_arguments", `${role} '${name}' not found on this sheet or in its groups`, { available: all.map(({ shape }) => String(shape.Name)).slice(0, 100) });
  return matches[0]!.shape;
}

/** The text of a shape, through the modern text frame where WPS has one. */
function textTarget(shape: WpsObject) {
  const modern = attempt<WpsObject>(() => shape.TextFrame2?.TextRange ?? null, null);
  if (modern) return { range: modern, color: (rgb: number) => { modern.Font.Fill.ForeColor.RGB = rgb; }, modern: true };
  const legacy = shape.TextFrame.Characters();
  return { range: legacy, color: (rgb: number) => { legacy.Font.Color = rgb; }, modern: false };
}

function readText(shape: WpsObject): string | null {
  if (["Group", "Line", "Image", "Chart"].includes(kindOf(shape))) return null;
  return attempt(() => String(textTarget(shape).range.Text ?? ""), null);
}

function applyStyle(shape: WpsObject, style: Style, text?: string): void {
  if (style.fillColor) shape.Fill.ForeColor.RGB = toColor(style.fillColor);
  if (style.lineColor === "none") shape.Line.Visible = false;
  else if (style.lineColor) { shape.Line.Visible = true; shape.Line.ForeColor.RGB = toColor(style.lineColor); }
  if (style.lineWeight !== undefined) shape.Line.Weight = style.lineWeight;
  const wantsText = text !== undefined || style.fontColor || style.fontSize !== undefined || style.fontName || style.bold !== undefined || style.horizontalAlignment;
  if (!wantsText) return;
  const target = textTarget(shape);
  if (text !== undefined) target.range.Text = text;
  if (style.fontColor) target.color(toColor(style.fontColor));
  if (style.fontSize !== undefined) target.range.Font.Size = style.fontSize;
  if (style.fontName) target.range.Font.Name = style.fontName;
  if (style.bold !== undefined) target.range.Font.Bold = style.bold;
  if (style.horizontalAlignment) {
    if (target.modern) target.range.ParagraphFormat.Alignment = ALIGN[style.horizontalAlignment];
    else shape.TextFrame.HorizontalAlignment = LEGACY_ALIGN[style.horizontalAlignment];
  }
}

function setBox(shape: WpsObject, box: Box): void {
  shape.Left = box.left;
  shape.Top = box.top;
  shape.Width = box.width;
  shape.Height = box.height;
}

/** An `anchor` (cell range) or explicit points as a box; a partial update keeps the rest of `current`. */
function resolveBox(sheet: WpsObject, place: Placement, current?: Box): Box | null {
  if (place.anchor) {
    const range = rangeOf(sheet, place.anchor);
    const [left, top, width, height] = [Number(range.Left), Number(range.Top), Number(range.Width), Number(range.Height)];
    const inset = Math.min(ANCHOR_INSET_PT, width / 4, height / 4);
    return { left: left + inset, top: top + inset, width: Math.max(1, width - 2 * inset), height: Math.max(1, height - 2 * inset) };
  }
  const given = [place.left, place.top, place.width, place.height];
  if (given.every((value) => value === undefined)) return null;
  if (!current && given.some((value) => value === undefined)) throw new ToolFailure("invalid_arguments", "give all of left/top/width/height, or an `anchor` range");
  return { left: place.left ?? current!.left, top: place.top ?? current!.top, width: place.width ?? current!.width, height: place.height ?? current!.height };
}

const boxOf = (shape: WpsObject): Box => ({ left: Number(shape.Left), top: Number(shape.Top), width: Number(shape.Width), height: Number(shape.Height) });

function edgePoint(box: Box, side: Side): { x: number; y: number } {
  const cx = box.left + box.width / 2, cy = box.top + box.height / 2;
  return { top: { x: cx, y: box.top }, bottom: { x: cx, y: box.top + box.height }, left: { x: box.left, y: cy }, right: { x: box.left + box.width, y: cy } }[side];
}

function infoOf(shape: WpsObject, text: string | null, warnings: string[] = []): ShapeInfo & { warnings?: string[] } {
  return {
    ...(warnings.length > 0 ? { warnings } : {}),
    id: idOf(shape), rotation: Number(attempt(() => shape.Rotation, 0)), name: String(shape.Name), type: kindOf(shape), text,
    left: round(Number(shape.Left)), top: round(Number(shape.Top)), width: round(Number(shape.Width)), height: round(Number(shape.Height)),
  };
}

function describe(shape: WpsObject, parentGroupId?: string): ShapeInfo {
  const text = readText(shape);
  const base: ShapeInfo = {
    ...infoOf(shape, text),
    textReadStatus: text === null ? "not_applicable" : text ? "read" : "empty",
    ...(parentGroupId ? { parentGroupId } : {}),
  };
  if (base.type !== "Line") return base;
  const format = attempt<WpsObject>(() => shape.ConnectorFormat, null);
  const end = (connected: boolean, which: "Begin" | "End") => (format && connected
    ? { id: idOf(format[`${which}ConnectedShape`]), name: String(format[`${which}ConnectedShape`].Name), site: Number(format[`${which}ConnectionSite`]) - 1 }
    : null);
  return {
    ...base,
    connection: {
      from: end(attempt(() => Boolean(format?.BeginConnected), false), "Begin"),
      to: end(attempt(() => Boolean(format?.EndConnected), false), "End"),
      connectorType: CONNECTOR_NAME[Number(attempt(() => format?.Type, 1))] ?? "Straight",
      beginArrow: ARROW_NAME[Number(attempt(() => shape.Line.BeginArrowheadStyle, 1))] ?? "None",
      endArrow: ARROW_NAME[Number(attempt(() => shape.Line.EndArrowheadStyle, 1))] ?? "None",
    },
  };
}

export async function listShapes(input: ListShapesInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const all = allShapes(sheet);
  const offset = input.offset ?? 0;
  const described = all.slice(offset, offset + (input.limit ?? 200)).map(({ shape, parentGroupId }) => describe(shape, parentGroupId));
  const hasMore = offset + described.length < all.length;
  return {
    sheet: String(sheet.Name), count: all.length, returned: described.length, hasMore, nextOffset: hasMore ? offset + described.length : null, shapes: described,
    readWarnings: [], textReadComplete: true, validation: validateFlow(described, offset > 0 || hasMore),
  };
}

export async function validateFlowchart(input: ValidateFlowchartInput): Promise<unknown> {
  return flowchartReport(await listShapes({ sheet: input.sheet, offset: 0, limit: input.maxShapes ?? 1000 }) as FlowchartListing);
}

/** Whether a shape of this name is on the sheet (in a group too). */
export function hasShape(sheet: WpsObject, name: string): boolean {
  return allShapes(sheet).some(({ shape }) => String(shape.Name) === name);
}

function assertFree(sheet: WpsObject, name: string, hint = "pick another name or use update_shape"): void {
  if (hasShape(sheet, name)) throw new ToolFailure("invalid_arguments", `a shape named '${name}' already exists${hint ? `; ${hint}` : ""}`);
}

export async function addShape(input: AddShapeInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const box = resolveBox(sheet, input)!;
  const name = input.name ?? `${input.type}_${suffix()}`;
  assertFree(sheet, name);
  const list = shapes(sheet);
  const shape = input.type === "TextBox"
    ? list.AddTextbox(1, box.left, box.top, box.width, box.height)
    : list.AddShape(AUTO_SHAPE[input.type]!, box.left, box.top, box.width, box.height);
  shape.Name = name;
  attempt(() => { if (shape.TextFrame2) shape.TextFrame2.VerticalAnchor = 3; else shape.TextFrame.VerticalAlignment = -4108; }, undefined);
  applyStyle(shape, { ...input, horizontalAlignment: input.horizontalAlignment ?? "Center" }, input.text);
  return infoOf(shape, input.text ?? null);
}

/** Properties that only make sense on shapes with a body; lines and connectors have an outline only. */
const BODY_ONLY_KEYS = ["text", "fillColor", "fontColor", "fontSize", "fontName", "bold", "horizontalAlignment"] as const;

export async function updateShape(input: UpdateShapeInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const shape = findShape(sheet, input.name);
  if (kindOf(shape) === "Line") {
    const unsupported = BODY_ONLY_KEYS.filter((key) => input[key] !== undefined);
    if (unsupported.length > 0) {
      throw new ToolFailure("invalid_arguments", `'${input.name}' is a line/connector, so ${unsupported.join(", ")} cannot be changed. Only lineColor, lineWeight and newName apply; to change anything else delete it with delete_shapes and add it again.`);
    }
  }
  const box = resolveBox(sheet, input, boxOf(shape));
  if (box) setBox(shape, box);
  applyStyle(shape, input, input.text);
  if (input.newName && input.newName !== input.name) {
    if (hasShape(sheet, input.newName)) throw new ToolFailure("invalid_arguments", `a shape named '${input.newName}' already exists`);
    shape.Name = input.newName;
  }
  const text = readText(shape);
  return { ...infoOf(shape, text), textReadStatus: text === null ? "not_applicable" : text ? "read" : "empty" };
}

export async function deleteShapes(input: DeleteShapesInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const present = allShapes(sheet);
  const deleted: string[] = [], notFound: string[] = [];
  for (const name of input.names) {
    const hit = present.find(({ shape }) => String(shape.Name) === name);
    if (hit) { hit.shape.Delete(); deleted.push(name); } else notFound.push(name);
  }
  return { sheet: String(sheet.Name), deleted, notFound };
}

/** Dash style and arrowheads shared by connectors and free lines. */
function styleLine(line: WpsObject, input: { arrow: "end" | "both" | "none" | "diamond"; dash: keyof typeof DASH; color?: string; weight?: number }): void {
  if (input.dash !== "solid") line.Line.DashStyle = DASH[input.dash];
  if (input.arrow === "diamond") line.Line.EndArrowheadStyle = ARROW.diamond;
  else if (input.arrow !== "none") line.Line.EndArrowheadStyle = ARROW.triangle;
  if (input.arrow === "both") line.Line.BeginArrowheadStyle = ARROW.triangle;
  if (input.color) line.Line.ForeColor.RGB = toColor(input.color);
  if (input.weight !== undefined) line.Line.Weight = input.weight;
}

export async function addLine(input: AddLineInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const start = rangeOf(sheet, input.from), end = rangeOf(sheet, input.to);
  const name = input.name ?? `Line_${suffix()}`;
  assertFree(sheet, name, "");
  const centre = (range: WpsObject) => ({ x: Number(range.Left) + Number(range.Width) / 2, y: Number(range.Top) + Number(range.Height) / 2 });
  const a = centre(start), b = centre(end);
  const line = shapes(sheet).AddLine(a.x, a.y, b.x, b.y);
  line.Name = name;
  styleLine(line, input);
  return { sheet: String(sheet.Name), name, from: input.from, to: input.to };
}

export async function addConnector(input: AddConnectorInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const from = findShape(sheet, input.from, "source shape");
  const to = findShape(sheet, input.to, "target shape");
  const [fromBox, toBox] = [boxOf(from), boxOf(to)];
  const fromSide: Side = input.fromSide === "auto" ? facingSide(fromBox, toBox) : input.fromSide;
  const toSide: Side = input.toSide === "auto" ? facingSide(toBox, fromBox) : input.toSide;
  const fromSite = input.fromSite ?? siteFor(kindOf(from), fromSide);
  const toSite = input.toSite ?? siteFor(kindOf(to), toSide);
  if (fromSite === null || toSite === null) {
    throw new ToolFailure("invalid_arguments", `connection sites are only known for rectangle/flowchart/ellipse shapes; pass fromSite/toSite for ${kindOf(from)} / ${kindOf(to)}`);
  }
  const start = edgePoint(fromBox, fromSide), end = edgePoint(toBox, toSide);
  const name = input.name ?? `Connector_${suffix()}`;
  assertFree(sheet, name, "");
  const line = shapes(sheet).AddConnector(CONNECTOR_TYPE[input.connectorType], start.x, start.y, end.x, end.y);
  line.Name = name;
  try {
    line.ConnectorFormat.BeginConnect(from, fromSite + 1); // VBA counts connection sites from 1
    line.ConnectorFormat.EndConnect(to, toSite + 1);
    styleLine(line, input);
  } catch (error) {
    attempt(() => line.Delete(), undefined); // a rejected site leaves an unattached line behind
    throw new ToolFailure("invalid_arguments", `could not attach connector (${error instanceof Error ? error.message : String(error)}); check fromSite/toSite`);
  }
  return { sheet: String(sheet.Name), name, from: input.from, to: input.to, fromSide, toSide, fromSite, toSite };
}
