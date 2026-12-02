import type {
  AlignShapesInput, GroupShapesInput, InsertSlideElementInput, RemoveSlideElementInput, SetShapeAltTextInput, SetShapeZOrderInput,
  SetSlideBackgroundInput, SetSlideHyperlinkInput, UngroupShapesInput, UpdateSlideShapeInput,
} from "../../../../protocol/src/index.js";
import { ToolFailure } from "../../executor/common.js";
import { computeAlignment, type Box } from "../../executor/powerpoint/shapes.js";
import { makeRef, parseShapeRef, round } from "../../executor/powerpoint/util.js";
import { attempt, type WpsObject } from "../api.js";
import { AUTO_SHAPE_EXAMPLES, autoShapeCode } from "../autoshape.js";
import { toColor } from "../color.js";
import { insertSlideTable } from "./tables.js";
import { requireShape, requireSlide, shapeTypeOf, shapesOf, slideSize } from "./model.js";

type Element = InsertSlideElementInput["element"];
type TextStyle = Extract<Element, { type: "textbox" }>["style"];

/** VBA's `PpParagraphAlignment`, `MsoConnectorType`, `MsoZOrderCmd` and `PpActionType`'s mouse click. */
const ALIGN = { Left: 1, Center: 2, Right: 3, Justify: 4 } as const;
const CONNECTOR = { Straight: 1, Elbow: 2, Curve: 3 } as const;
const ZORDER = { bring_to_front: 0, send_to_back: 1, bring_forward: 2, send_backward: 3 } as const;
const MOUSE_CLICK = 1;
const HORIZONTAL_TEXT = 1;

function applyTextStyle(shape: WpsObject, style: TextStyle): void {
  if (!style) return;
  const range = shape.TextFrame.TextRange;
  if (style.font !== undefined) range.Font.Name = style.font;
  if (style.size !== undefined) range.Font.Size = style.size;
  if (style.bold !== undefined) range.Font.Bold = style.bold;
  if (style.italic !== undefined) range.Font.Italic = style.italic;
  if (style.color !== undefined) range.Font.Color.RGB = toColor(style.color);
  if (style.align !== undefined) range.ParagraphFormat.Alignment = ALIGN[style.align];
}

function resolveAutoShape(name: string): number {
  const code = autoShapeCode(name);
  if (code === undefined) throw new ToolFailure("invalid_arguments", `'${name}' is not a PowerPoint shape type; examples: ${AUTO_SHAPE_EXAMPLES}`);
  return code;
}

const geometry = (shape: WpsObject) => ({ left: round(Number(shape.Left)), top: round(Number(shape.Top)), width: round(Number(shape.Width)), height: round(Number(shape.Height)) });

/** A new shape's id, as `list_slide_shapes` will report it. */
function idOf(slide: WpsObject, shape: WpsObject): string {
  const found = shapesOf(slide).find((candidate) => candidate.shape === shape || candidate.name === String(shape.Name));
  return found?.id ?? String(attempt(() => shape.Id, shape.Name));
}

export async function insertSlideElement(input: InsertSlideElementInput): Promise<unknown> {
  const element = input.element;
  if (element.type === "table") return insertSlideTable({ slide_id: input.slide_id, ...element });
  const slide = requireSlide(input.slide_id);
  const { left, top, width, height } = element;
  const shapes = slide.Shapes;
  let shape: WpsObject;
  switch (element.type) {
    case "textbox":
      shape = shapes.AddTextbox(HORIZONTAL_TEXT, left, top, width, height);
      shape.TextFrame.TextRange.Text = element.text;
      applyTextStyle(shape, element.style);
      break;
    case "shape":
      shape = shapes.AddShape(resolveAutoShape(element.shape), left, top, width, height);
      if (element.fill !== undefined) shape.Fill.ForeColor.RGB = toColor(element.fill);
      if (element.line !== undefined) shape.Line.ForeColor.RGB = toColor(element.line);
      if (element.line_weight !== undefined) {
        if (element.line_weight === 0) shape.Line.Visible = false; else shape.Line.Weight = element.line_weight;
      }
      if (element.text !== undefined) {
        shape.TextFrame.TextRange.Text = element.text;
        applyTextStyle(shape, element.style);
      }
      break;
    case "line":
      shape = shapes.AddConnector(CONNECTOR[element.connector], left, top, left + width, top + height);
      if (element.line !== undefined) shape.Line.ForeColor.RGB = toColor(element.line);
      if (element.line_weight !== undefined) shape.Line.Weight = element.line_weight;
      break;
  }
  if (element.name) shape.Name = element.name;
  const shapeId = idOf(slide, shape);
  return {
    summary: `Added a ${element.type} to slide ${input.slide_id}${shape.Name ? ` ("${String(shape.Name)}")` : ""}`,
    slide_id: input.slide_id,
    ref: makeRef(input.slide_id, shapeId),
    shape_id: shapeId,
    name: String(shape.Name),
    type: shapeTypeOf(shape),
    ...geometry(shape),
  };
}

export async function removeSlideElement(input: RemoveSlideElementInput): Promise<unknown> {
  const slide = requireSlide(input.slide_id);
  const all = shapesOf(slide);
  const wanted = [...new Set(input.shape_ids)];
  const found = wanted.map((id) => all.find((shape) => shape.id === id)).filter((shape): shape is NonNullable<typeof shape> => shape !== undefined);
  const missing = wanted.filter((id) => !all.some((shape) => shape.id === id));
  if (found.length === 0) throw new ToolFailure("invalid_arguments", `none of the shapes (${wanted.join(", ")}) exist on slide ${input.slide_id}; list them with list_slide_shapes`);
  for (const shape of found) shape.shape.Delete();
  return {
    summary: `Removed ${found.length} shape(s) from slide ${input.slide_id}: ${found.map((shape) => shape.name).join(", ")}`,
    slide_id: input.slide_id,
    removed: found.map((shape) => ({ ref: makeRef(input.slide_id, shape.id), name: shape.name })),
    not_found: missing,
  };
}

export async function updateSlideShape(input: UpdateSlideShapeInput): Promise<unknown> {
  const { data, slideId } = requireShape(input.ref);
  const shape = data.shape;
  const before = { left: Number(shape.Left), top: Number(shape.Top), width: Number(shape.Width), height: Number(shape.Height) };
  let { width, height } = input;
  const proportional = input.keep_proportions !== false && before.width > 0 && before.height > 0;
  if (proportional && width !== undefined && height === undefined) height = round(before.height * width / before.width, 2);
  if (proportional && height !== undefined && width === undefined) width = round(before.width * height / before.height, 2);
  if (input.left !== undefined) shape.Left = input.left;
  if (input.top !== undefined) shape.Top = input.top;
  if (width !== undefined) shape.Width = width;
  if (height !== undefined) shape.Height = height;
  if (input.name !== undefined) shape.Name = input.name;
  return {
    summary: `Updated ${data.type.toLowerCase()} "${String(shape.Name)}" on slide ${slideId}`,
    ref: input.ref,
    name: String(shape.Name),
    before: { left: round(before.left), top: round(before.top), width: round(before.width), height: round(before.height) },
    ...geometry(shape),
  };
}

export async function setShapeZOrder(input: SetShapeZOrderInput): Promise<unknown> {
  const { data } = requireShape(input.ref);
  const before = Number(data.shape.ZOrderPosition);
  data.shape.ZOrder(ZORDER[input.action]);
  const after = Number(data.shape.ZOrderPosition);
  return { summary: `${input.action.replace(/_/g, " ")}: ${data.name} is now at layer ${after} (was ${before})`, ref: input.ref, z_before: before, z_after: after };
}

/** Shape kinds that can be grouped safely; placeholders, tables, charts and media are refused up front. */
const GROUPABLE_TYPES = new Set(["GeometricShape", "TextBox", "Image", "Line", "Freeform", "Group", "Callout", "Graphic"]);
const MAX_GROUP_SHAPES = 20;

export async function groupShapes(input: GroupShapesInput): Promise<unknown> {
  const slide = requireSlide(input.slide_id);
  const ids = [...new Set(input.shape_ids)];
  if (ids.length > MAX_GROUP_SHAPES) {
    throw new ToolFailure("invalid_arguments", `${ids.length} shapes is too many for one group (limit ${MAX_GROUP_SHAPES}). Group them in batches of up to ${MAX_GROUP_SHAPES}, then group the resulting groups together.`);
  }
  const all = shapesOf(slide);
  const chosen = ids.map((id) => all.find((shape) => shape.id === id));
  const missing = ids.filter((_, i) => !chosen[i]);
  if (missing.length) throw new ToolFailure("invalid_arguments", `shapes ${missing.join(", ")} do not exist on slide ${input.slide_id}; list them with list_slide_shapes`);
  if (ids.length < 2) throw new ToolFailure("invalid_arguments", "a group needs at least two different shapes");
  const blocked = chosen.filter((shape) => !GROUPABLE_TYPES.has(shape!.type));
  if (blocked.length) {
    throw new ToolFailure("invalid_arguments", `these shapes cannot be grouped: ${blocked.map((shape) => `${shape!.id} "${shape!.name}" (${shape!.type})`).join(", ")}. Placeholders, tables, charts and media stay out of groups; leave them out of shape_ids and group the rest.`);
  }
  let group: WpsObject;
  try {
    group = slide.Shapes.Range(chosen.map((shape) => shape!.name)).Group();
    if (input.name) group.Name = input.name;
  } catch (error) {
    throw new ToolFailure("office_error", `WPS could not group these shapes: ${error instanceof Error ? error.message : String(error)}. Try fewer shapes, or arrange them with align_shapes instead of grouping.`);
  }
  const groupId = idOf(slide, group);
  return {
    summary: `Grouped ${ids.length} shapes on slide ${input.slide_id} as "${String(group.Name)}"`,
    slide_id: input.slide_id,
    ref: makeRef(input.slide_id, groupId),
    shape_id: groupId,
    name: String(group.Name),
    grouped: ids,
    note: "The grouped shapes now live inside the group; their old refs may stop working until the group is ungrouped.",
  };
}

export async function ungroupShapes(input: UngroupShapesInput): Promise<unknown> {
  const { slide, data, slideId } = requireShape(input.ref);
  if (data.type !== "Group") throw new ToolFailure("invalid_arguments", `${input.ref} is a ${data.type} shape, not a group`);
  const before = new Set(shapesOf(slide).map((shape) => shape.id));
  try {
    data.shape.Ungroup();
  } catch (error) {
    throw new ToolFailure("office_error", `WPS could not ungroup ${input.ref}: ${error instanceof Error ? error.message : String(error)}`);
  }
  const released = shapesOf(slide).filter((shape) => !before.has(shape.id));
  return {
    summary: `Ungrouped "${data.name}" into ${released.length} shape(s)`,
    slide_id: slideId,
    released: released.map((shape) => ({ ref: makeRef(slideId, shape.id), id: shape.id, name: shape.name })),
  };
}

export async function alignShapes(input: AlignShapesInput): Promise<unknown> {
  const slide = requireSlide(input.slide_id);
  const ids = [...new Set(input.shape_ids)];
  const all = shapesOf(slide);
  const found = ids.map((id) => all.find((shape) => shape.id === id));
  const missing = ids.filter((_, i) => !found[i]);
  if (missing.length) throw new ToolFailure("invalid_arguments", `shapes ${missing.join(", ")} do not exist on slide ${input.slide_id}; list them with list_slide_shapes`);

  const relativeTo = input.relative_to ?? "shapes";
  const boxes: Box[] = found.map((shape) => ({ id: shape!.id, left: shape!.left, top: shape!.top, width: shape!.width, height: shape!.height }));
  const plan = computeAlignment(boxes, { align: input.align, distribute: input.distribute, relativeTo, slide: relativeTo === "slide" ? slideSize() : null });
  const moved: Array<{ ref: string; name: string; left: number; top: number }> = [];
  for (const shape of found) {
    const next = plan.get(shape!.id)!;
    if (Math.abs(next.left - shape!.left) < 0.01 && Math.abs(next.top - shape!.top) < 0.01) continue;
    shape!.shape.Left = next.left;
    shape!.shape.Top = next.top;
    moved.push({ ref: makeRef(input.slide_id, shape!.id), name: shape!.name, left: next.left, top: next.top });
  }
  const what = [input.align && `aligned ${input.align}`, input.distribute && `distributed ${input.distribute}ly`].filter(Boolean).join(" and ");
  return {
    summary: moved.length ? `${what[0]!.toUpperCase()}${what.slice(1)}: moved ${moved.length} of ${ids.length} shapes on slide ${input.slide_id}` : `Nothing to move: the shapes were already ${what}`,
    slide_id: input.slide_id,
    relative_to: relativeTo,
    moved,
  };
}

export async function setShapeAltText(input: SetShapeAltTextInput): Promise<unknown> {
  const { data } = requireShape(input.ref);
  if (input.title !== undefined) data.shape.Title = input.title;
  if (input.description !== undefined) data.shape.AlternativeText = input.description;
  return { summary: `Set the alt text of ${input.ref}`, ref: input.ref, title: input.title, description: input.description, method: "api" };
}

export async function setSlideHyperlink(input: SetSlideHyperlinkInput): Promise<unknown> {
  const { data } = requireShape(input.ref);
  const link = data.shape.ActionSettings.Item(MOUSE_CLICK).Hyperlink;
  link.Address = input.url;
  if (input.tooltip !== undefined) link.ScreenTip = input.tooltip;
  return { summary: `Linked ${input.ref} to ${input.url}`, ref: input.ref, url: input.url };
}

export async function setSlideBackground(input: SetSlideBackgroundInput): Promise<unknown> {
  const slide = requireSlide(input.slide_id);
  slide.FollowMasterBackground = false;
  const fill = slide.Background.Fill;
  fill.Solid();
  fill.ForeColor.RGB = toColor(input.color);
  return { summary: `Set the background of slide ${input.slide_id} to ${input.color}`, slide_id: input.slide_id, color: input.color, method: "api" };
}
