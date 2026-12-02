import type { ExportSlideImageInput, VerifySlideVisualInput, VerifySlidesInput } from "../../../../protocol/src/index.js";
import { ToolFailure } from "../../executor/common.js";
import { TEXT_TYPES, type ShapeInfo } from "../../executor/powerpoint/model.js";
import { analyzeSlide, type VerifyIssue } from "../../executor/powerpoint/verify.js";
import { round } from "../../executor/powerpoint/util.js";
import { attempt, type WpsObject } from "../api.js";
import { fromColor } from "../color.js";
import { requireSlide, shapesOf, slideIds, slideSize, textOf } from "./model.js";

/** Slides checked when verify_slides gets no slide_ids. */
const MAX_SLIDES = 100;
const MAX_ISSUES = 200;
const order = { error: 0, warning: 1, info: 2 } as const;
/** `MsoAutoSize` and `MsoFillType.msoFillSolid`. */
const AUTO_SIZE = ["AutoSizeNone", "AutoSizeShapeToFitText", "AutoSizeTextToFitShape"] as const;
const FILL_SOLID = 1;

/** What the geometry checks read about each shape of a slide, from WPS's object model. */
function infoOf(slide: WpsObject): ShapeInfo[] {
  return shapesOf(slide).map((data): ShapeInfo => {
    const shape = data.shape;
    const text = TEXT_TYPES.has(data.type) ? textOf(shape) : undefined;
    const info: ShapeInfo = {
      id: data.id, name: data.name, type: data.type, z: data.z, left: data.left, top: data.top, width: data.width, height: data.height,
      placeholder: data.placeholder, contained: null, shape: shape as never, // the live shape of the analysis is only read by the Office tools
      ...(text !== undefined ? { text } : {}),
    };
    if (text !== undefined) {
      const range = shape.TextFrame.TextRange;
      info.fontSize = attempt(() => Number(range.Font.Size), null);
      info.fontColor = attempt(() => fromColor(Number(range.Font.Color.RGB)), null);
      info.autoSize = attempt(() => AUTO_SIZE[Number(shape.TextFrame2.AutoSize)], undefined);
      info.wordWrap = attempt(() => Number(shape.TextFrame.WordWrap) !== 0, true);
      info.margins = attempt(() => ({ left: Number(shape.TextFrame.MarginLeft), right: Number(shape.TextFrame.MarginRight), top: Number(shape.TextFrame.MarginTop), bottom: Number(shape.TextFrame.MarginBottom) }), undefined);
    }
    const solid = attempt(() => Number(shape.Fill.Type) === FILL_SOLID && Boolean(shape.Fill.Visible), false);
    if (solid) { info.fillType = "Solid"; info.fillColor = attempt(() => fromColor(Number(shape.Fill.ForeColor.RGB)), undefined); }
    return info;
  });
}

function analyze(ids: string[]): { issues: VerifyIssue[]; shapes: number } {
  const size = slideSize();
  const issues: VerifyIssue[] = [];
  let shapes = 0;
  for (const id of ids) {
    const infos = infoOf(requireSlide(id));
    shapes += infos.length;
    issues.push(...analyzeSlide(id, infos, size));
  }
  return { issues, shapes };
}

export async function verifySlides(input: VerifySlidesInput): Promise<unknown> {
  const all = slideIds();
  const wanted = input.slide_ids ? [...new Set(input.slide_ids)] : all.slice(0, MAX_SLIDES);
  for (const id of wanted) requireSlide(id);
  const size = slideSize();
  const { issues, shapes } = analyze(wanted);
  issues.sort((a, b) => order[a.severity] - order[b.severity]);
  const notes: string[] = [];
  if (!size) notes.push("The slide size is unknown, so off-slide and background checks were skipped.");
  if (!input.slide_ids && all.length > MAX_SLIDES) notes.push(`Only the first ${MAX_SLIDES} of ${all.length} slides were checked; pass slide_ids for the others.`);
  notes.push("Geometry checks are estimates; use verify_slide_visual to look at the rendered slide.");
  const shown = issues.slice(0, MAX_ISSUES);
  return {
    summary: issues.length === 0 ? `Checked ${wanted.length} slide(s): no issues found` : `Checked ${wanted.length} slide(s): ${issues.length} issue(s)`,
    issues: shown,
    issues_truncated: issues.length > shown.length,
    checked: { slides: wanted.length, shapes },
    slide_size: size ? { width: round(size.width), height: round(size.height), unit: "pt" } : null,
    notes,
  };
}

/** `export_slide_image` and the picture half of `verify_slide_visual`: the slide as PNG, written to the file the bridge named (it reads it back). */
function renderSlide(slideId: string, width: number, exportPath: string | undefined): { mimeType: "image/png"; path: string } {
  if (!exportPath) throw new ToolFailure("unsupported", "this WPS pane cannot render a slide without the bridge handing it a file to write");
  const slide = requireSlide(slideId);
  const size = slideSize();
  const height = Math.max(1, Math.round(width * (size ? size.height / size.width : 9 / 16)));
  try {
    slide.Export(exportPath, "PNG", width, height);
  } catch (error) {
    throw new ToolFailure("office_error", `WPS could not render slide ${slideId} as a picture: ${error instanceof Error ? error.message : String(error)}`);
  }
  return { mimeType: "image/png", path: exportPath };
}

export async function exportSlideImage(input: ExportSlideImageInput & { exportPath?: string }): Promise<unknown> {
  const width = input.width ?? 960;
  const image = renderSlide(input.slide_id, width, input.exportPath);
  return { summary: `Rendered slide ${input.slide_id} at ${width}px wide`, slide_id: input.slide_id, width, image };
}

/** The rendered image plus the geometry issues of the same slide: the "look at it" half of verification. */
export async function verifySlideVisual(input: VerifySlideVisualInput & { exportPath?: string }): Promise<unknown> {
  const width = input.width ?? 960;
  const image = renderSlide(input.slide_id, width, input.exportPath);
  const issues = analyze([input.slide_id]).issues.sort((a, b) => order[a.severity] - order[b.severity]).slice(0, MAX_ISSUES);
  return {
    summary: `Rendered slide ${input.slide_id}: ${issues.length} geometry issue(s)`,
    slide_id: input.slide_id,
    width,
    issues,
    note: "Look at the image for overlapping, clipped or unbalanced content; the issues list is a geometry estimate.",
    image,
  };
}
