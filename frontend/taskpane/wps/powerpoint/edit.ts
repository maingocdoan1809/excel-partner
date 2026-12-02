import type { AddSlideInput, DuplicateSlideInput, EditSlideTextInput, ModifyPresentationStructureInput, MoveSlideInput, SetSlideNotesInput } from "../../../../protocol/src/index.js";
import { ToolFailure } from "../../executor/common.js";
import { TEXT_TYPES, publicShape } from "../../executor/powerpoint/model.js";
import { clip, slideNotFound } from "../../executor/powerpoint/util.js";
import type { WpsObject } from "../api.js";
import { PP, presentation, requireShape, requireSlide, shapesOf, slideIdOf, slideIds, slides, textOf, toShapeText } from "./model.js";
import { findLayout } from "./read.js";

/* edit_slide_text */

interface Outcome { ref: string; ok: boolean; name?: string; before?: string; characters?: number; error?: string }

/** Replace the text of one shape; a shape that cannot take text is reported, not thrown, so the others are still edited. */
function editOne(ref: string, text: string): Outcome {
  let found: ReturnType<typeof requireShape>;
  try {
    found = requireShape(ref);
  } catch (error) {
    return { ref, ok: false, error: error instanceof Error ? error.message : String(error) };
  }
  const { data } = found;
  if (!TEXT_TYPES.has(data.type)) {
    return { ref, ok: false, error: data.type === "Table" ? `${ref} is a table; use edit_slide_table to change its cells` : `${ref} is a ${data.type} shape and has no text frame` };
  }
  const before = textOf(data.shape);
  if (before === undefined) return { ref, ok: false, error: `${ref} has no editable text frame (it may be a placeholder holding a picture, chart or table)` };
  try {
    data.shape.TextFrame.TextRange.Text = toShapeText(text);
  } catch (error) {
    return { ref, ok: false, error: `could not write the text: ${error instanceof Error ? error.message : String(error)}` };
  }
  return { ref, ok: true, name: data.name, before: clip(before, 200).text, characters: text.length };
}

export async function editSlideText(input: EditSlideTextInput): Promise<unknown> {
  const edits = input.edits ?? [{ ref: input.ref!, text: input.text! }];
  const results = edits.map((edit) => editOne(edit.ref, edit.text));
  const edited = results.filter((r) => r.ok).length;
  if (edited === 0) {
    throw new ToolFailure("invalid_arguments", results.length === 1 ? results[0]!.error! : `no shape was edited: ${results[0]!.error}`, { results });
  }
  return {
    summary: edited === 1 ? `Edited the text of ${results.find((r) => r.ok)!.ref}` : `Edited the text of ${edited} shapes${edited < results.length ? ` (${results.length - edited} skipped)` : ""}`,
    edited,
    failed: results.length - edited,
    results,
    note: "The text was replaced as plain text; formatting that differed inside the shape (mixed fonts, bold words, links) can be lost.",
  };
}

/* notes */

export async function setSlideNotes(input: SetSlideNotesInput): Promise<unknown> {
  const slide = requireSlide(input.slide_id);
  const position = slideIds().indexOf(input.slide_id) + 1;
  let placeholder: WpsObject;
  try { placeholder = slide.NotesPage.Shapes.Placeholders.Item(PP.notesBody); } catch { placeholder = null; }
  if (!placeholder) throw new ToolFailure("office_error", `Slide ${position} has no notes page to write to; ask the person to type the notes in the Notes pane.`);
  placeholder.TextFrame.TextRange.Text = toShapeText(input.text);
  return {
    summary: input.text === "" ? `Cleared the notes of slide ${position}` : `Set the notes of slide ${position} (${input.text.length} characters)`,
    slide_id: input.slide_id,
    position,
  };
}

/* slides */

/** The result of adding a slide, shared by add_slide and modify_presentation_structure. */
function addSlideIn(input: { layout_id: string; master_id?: string; position?: number }): Record<string, unknown> {
  const layout = findLayout(input.layout_id, input.master_id);
  const count = slides().length;
  const wanted = Math.min(input.position ?? count + 1, count + 1);
  const slide = presentation().Slides.AddSlide(wanted, layout.layout);
  const id = slideIdOf(slide);
  const ids = slideIds();
  return {
    summary: `Added slide ${ids.indexOf(id) + 1} (id ${id}) with layout "${layout.name}"`,
    slide_id: id,
    position: ids.indexOf(id) + 1,
    slide_count: ids.length,
    layout: layout.name,
    shapes: shapesOf(slide).map((info) => publicShape(id, info)),
  };
}

export async function addSlide(input: AddSlideInput): Promise<unknown> {
  return addSlideIn(input);
}

export async function duplicateSlide(input: DuplicateSlideInput): Promise<unknown> {
  const source = requireSlide(input.slide_id);
  const copy = source.Duplicate().Item(1);
  const count = slides().length;
  if (input.position !== undefined) copy.MoveTo(Math.min(input.position, count));
  const id = slideIdOf(copy);
  const ids = slideIds();
  return {
    summary: `Duplicated slide ${input.slide_id} as slide ${ids.indexOf(id) + 1} (id ${id})`,
    source_slide_id: input.slide_id,
    slide_id: id,
    position: ids.indexOf(id) + 1,
    slide_count: ids.length,
    shape_count: shapesOf(copy).length,
    note: "The copy has a new slide id; its shapes keep their ids, so refs are '<new slide id>:<shape id>'.",
  };
}

function moveSlideIn(slideId: string, position: number): Record<string, unknown> {
  const slide = requireSlide(slideId);
  const ids = slideIds();
  const from = ids.indexOf(slideId);
  const target = Math.min(position, ids.length);
  if (target !== from + 1) slide.MoveTo(target);
  const now = slideIds().indexOf(slideId) + 1;
  return {
    summary: target === from + 1 ? `Slide ${slideId} is already at position ${now}` : `Moved slide ${slideId} from position ${from + 1} to ${now}`,
    slide_id: slideId,
    from: from + 1,
    position: now,
    slide_count: ids.length,
    ...(position > ids.length ? { note: `position ${position} is past the last slide, so the slide went to the end` } : {}),
  };
}

export async function moveSlide(input: MoveSlideInput): Promise<unknown> {
  return moveSlideIn(input.slide_id, input.position);
}

export async function modifyPresentationStructure(input: ModifyPresentationStructureInput): Promise<unknown> {
  if (input.operation === "add") return addSlideIn({ layout_id: input.layout_id!, position: input.position });
  if (input.operation === "move") return moveSlideIn(input.slide_id!, input.position!);

  const wanted = [...new Set([...(input.slide_ids ?? []), ...(input.slide_id ? [input.slide_id] : [])])];
  const ids = slideIds();
  const missing = wanted.filter((id) => !ids.includes(id));
  if (missing.length) throw slideNotFound(missing[0]!, ids);
  if (!input.confirm_delete) {
    throw new ToolFailure(
      "confirmation_required",
      `Deleting ${wanted.length} slide(s) (${wanted.join(", ")}) needs the person's approval: ask them, then repeat with confirm_delete: true. Editing the slide in place is usually better than deleting and rebuilding it.`,
    );
  }
  if (wanted.length >= ids.length) {
    throw new ToolFailure("invalid_arguments", "refusing to delete every slide; a presentation needs at least one. Delete the others or edit this one in place.");
  }
  for (const id of wanted) requireSlide(id).Delete();
  const after = slideIds();
  return {
    summary: `Deleted ${wanted.length} slide(s): ${wanted.join(", ")}`,
    deleted: wanted,
    slide_count: after.length,
    remaining_slide_ids: after.slice(0, 200),
  };
}
