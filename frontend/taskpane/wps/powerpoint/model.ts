import { ToolFailure } from "../../executor/common.js";
import { findTitleShape } from "../../executor/powerpoint/model.js";
import { makeRef, normalizeText, parseShapeRef, slideNotFound } from "../../executor/powerpoint/util.js";
import type { SlideSize } from "../../executor/powerpoint/ooxml.js";
import { attempt, wpsPaneDocument, type WpsObject } from "../api.js";

/** The VBA constants WPS Presentation shares with PowerPoint (it does not export them to the page). */
export const PP = {
  shapeAuto: 1, shapeCallout: 2, shapeChart: 3, shapeFreeform: 5, shapeGroup: 6, shapeLine: 9, shapeLinkedPicture: 11, shapePicture: 13,
  shapePlaceholder: 14, shapeMedia: 16, shapeTextBox: 17, shapeTable: 19, shapeSmartArt: 24,
  selectionSlides: 1, selectionShapes: 2, selectionText: 3,
  notesBody: 2,
} as const;

const SHAPE_TYPES: Record<number, string> = {
  [PP.shapeAuto]: "GeometricShape", [PP.shapeCallout]: "Callout", [PP.shapeChart]: "Chart", [PP.shapeFreeform]: "Freeform", [PP.shapeGroup]: "Group",
  [PP.shapeLine]: "Line", [PP.shapeLinkedPicture]: "Image", [PP.shapePicture]: "Image", [PP.shapePlaceholder]: "Placeholder", [PP.shapeMedia]: "Media",
  [PP.shapeTextBox]: "TextBox", [PP.shapeTable]: "Table", [PP.shapeSmartArt]: "SmartArt",
};

const PLACEHOLDER_TYPES: Record<number, string> = {
  1: "Title", 2: "Body", 3: "CenterTitle", 4: "Subtitle", 5: "VerticalTitle", 6: "VerticalBody", 7: "Content", 8: "Chart", 9: "Image",
  10: "Media", 11: "OrgChart", 12: "Table", 13: "SlideNumber", 14: "Header", 15: "Footer", 16: "Date", 17: "VerticalContent", 18: "Image",
};

export const presentation = (): WpsObject => wpsPaneDocument.document("powerpoint");

/** The slide size in points, or null when WPS does not say. */
export function slideSize(): SlideSize | null {
  const setup = attempt<WpsObject>(() => presentation().PageSetup, null);
  const width = Number(attempt(() => setup?.SlideWidth, 0)), height = Number(attempt(() => setup?.SlideHeight, 0));
  return width > 0 && height > 0 ? { width, height, source: "pageSetup" } : null;
}

export function slides(): WpsObject[] {
  const all = presentation().Slides;
  const list: WpsObject[] = [];
  for (let i = 1; i <= all.Count; i++) list.push(all.Item(i));
  return list;
}

/** WPS numbers a slide for good (its SlideID survives moves), so that stands for the id. */
export const slideIdOf = (slide: WpsObject): string => String(slide.SlideID);

export function slideIds(): string[] {
  return slides().map(slideIdOf);
}

/** The slide with this id, or a ToolFailure that lists the real ids. */
export function requireSlide(slideId: string): WpsObject {
  const all = slides();
  const slide = all.find((candidate) => slideIdOf(candidate) === slideId);
  if (!slide) throw slideNotFound(slideId, all.map(slideIdOf));
  return slide;
}

export interface ShapeData {
  id: string;
  name: string;
  type: string;
  z: number;
  left: number;
  top: number;
  width: number;
  height: number;
  placeholder: string | null;
  /** The live shape, for follow-up reads and writes. */
  shape: WpsObject;
}

export function shapeTypeOf(shape: WpsObject): string {
  // A connector or line is an auto-shape with a flag in WPS; the tools call it a Line.
  if (attempt(() => Boolean(shape.Connector), false)) return "Line";
  return SHAPE_TYPES[Number(attempt(() => shape.Type, 0))] ?? "Unsupported";
}

/** The shapes of a slide, bottom of the stacking order first. */
export function shapesOf(slide: WpsObject): ShapeData[] {
  const all = slide.Shapes;
  const out: ShapeData[] = [];
  for (let i = 1; i <= all.Count; i++) {
    const shape = all.Item(i);
    const type = shapeTypeOf(shape);
    out.push({
      id: String(attempt(() => shape.Id, i)),
      name: String(attempt(() => shape.Name, "")),
      type,
      z: Number(attempt(() => shape.ZOrderPosition, i)),
      left: Number(attempt(() => shape.Left, 0)),
      top: Number(attempt(() => shape.Top, 0)),
      width: Number(attempt(() => shape.Width, 0)),
      height: Number(attempt(() => shape.Height, 0)),
      placeholder: type === "Placeholder" ? PLACEHOLDER_TYPES[Number(attempt(() => shape.PlaceholderFormat.Type, 0))] ?? null : null,
      shape,
    });
  }
  return out;
}

/** The shape a ref names ("<slideId>:<shapeId>"), with the slide it is on. */
export function requireShape(ref: string): { slide: WpsObject; data: ShapeData; slideId: string } {
  const { slideId, shapeId } = parseShapeRef(ref);
  const slide = requireSlide(slideId);
  const data = shapesOf(slide).find((candidate) => candidate.id === shapeId);
  if (!data) throw new ToolFailure("invalid_arguments", `shape '${makeRef(slideId, shapeId)}' does not exist; list the shapes of the slide with list_slide_shapes`);
  return { slide, data, slideId };
}

/** The text of a shape, or undefined when it has no text frame (or WPS will not say). */
export function textOf(shape: WpsObject): string | undefined {
  if (!attempt(() => Boolean(shape.HasTextFrame), false)) return undefined;
  return attempt(() => normalizeText(String(shape.TextFrame.TextRange.Text ?? "")), undefined);
}

/** Title text of one slide (first non-empty line), "" when it has no title shape. */
export function slideTitle(shapes: ShapeData[]): string {
  const title = findTitleShape(shapes);
  if (!title) return "";
  const line = (textOf(title.shape) ?? "").split("\n").find((l) => l.trim() !== "")?.trim() ?? "";
  return line.length > 150 ? `${line.slice(0, 150)}...` : line;
}

/** The text of the notes page of a slide, "" when it has none. */
export function notesOf(slide: WpsObject): string {
  return attempt(() => {
    const placeholder = slide.NotesPage.Shapes.Placeholders.Item(PP.notesBody);
    return normalizeText(String(placeholder.TextFrame.TextRange.Text ?? ""));
  }, "");
}

/** The text to put in a shape: a line break of the tools is a paragraph mark there. */
export function toShapeText(text: string): string {
  return text.replace(/\r\n?|\n/g, "\r");
}
