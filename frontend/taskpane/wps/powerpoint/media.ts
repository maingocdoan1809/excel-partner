import type { ResolvedInsertImageInput } from "../../../../protocol/src/index.js";
import { ToolFailure } from "../../executor/common.js";
import { centreIn, fitImage, naturalSize } from "../../executor/image-layout.js";
import { makeRef, round } from "../../executor/powerpoint/util.js";
import { attempt, wpsApp } from "../api.js";
import { requireSlide, shapesOf, slideIdOf, slides, slideSize } from "./model.js";

/** The slide the person is looking at, as its id. */
function selectedSlideId(): string {
  const view = attempt(() => wpsApp().ActiveWindow.View.Slide, null);
  if (view) return slideIdOf(view);
  const first = slides()[0];
  if (!first) throw new ToolFailure("invalid_arguments", "the presentation has no slides");
  return slideIdOf(first);
}

/** insert_image in WPS Presentation: a picture on a slide, from the file the bridge wrote. */
export async function insertImage(input: ResolvedInsertImageInput & { imagePath?: string }): Promise<unknown> {
  if (!input.imagePath) throw new ToolFailure("invalid_arguments", "the picture did not reach the task pane as a file; this WPS pane needs the bridge to hand it files");
  const slideId = input.slide_id ?? selectedSlideId();
  const slide = requireSlide(slideId);
  const size = slideSize();

  // With a size the picture is fitted before it goes in; without one it keeps its own size (-1) and is centred.
  const own = naturalSize(input);
  const requested = input.width !== undefined || input.height !== undefined;
  const fitted = own ? fitImage(own, { width: input.width, height: input.height }, size) : null;
  if (!fitted && requested) throw new ToolFailure("invalid_arguments", "this picture does not say how big it is, so width and height cannot be applied; leave them out");
  const place = fitted
    ? (input.left !== undefined || input.top !== undefined || !size
      ? { ...fitted, left: input.left ?? 0, top: input.top ?? 0 }
      : centreIn({ left: 0, top: 0, width: size.width, height: size.height }, fitted))
    : null;

  const picture = slide.Shapes.AddPicture(input.imagePath, false, true, place?.left ?? 0, place?.top ?? 0, place?.width ?? -1, place?.height ?? -1);
  if (!place && size) {
    const box = centreIn({ left: 0, top: 0, width: size.width, height: size.height }, fitImage({ width: Number(picture.Width), height: Number(picture.Height) }, {}, size));
    picture.LockAspectRatio = false;
    picture.Left = box.left; picture.Top = box.top; picture.Width = box.width; picture.Height = box.height;
    picture.LockAspectRatio = true;
  }
  if (input.name) picture.Name = input.name;
  if (input.alt_text) picture.AlternativeText = input.alt_text;
  const added = shapesOf(slide).find((candidate) => candidate.name === String(picture.Name));
  const shapeId = added?.id ?? String(picture.Name);
  return {
    summary: `Added a picture to slide ${slideId} ("${String(picture.Name)}", ${input.sourceLabel})`,
    slide_id: slideId,
    ref: makeRef(slideId, shapeId),
    shape_id: shapeId,
    name: String(picture.Name),
    left: round(Number(picture.Left)),
    top: round(Number(picture.Top)),
    width: round(Number(picture.Width)),
    height: round(Number(picture.Height)),
    source: input.sourceLabel,
  };
}
