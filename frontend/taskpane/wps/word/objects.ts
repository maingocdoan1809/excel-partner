import type { ManageContentControlsInput, ManageDocPicturesInput, ResolvedInsertImageInput } from "../../../../protocol/src/index.js";
import { ToolFailure } from "../../executor/common.js";
import { fitImage, naturalSize, type Size } from "../../executor/image-layout.js";
import { assertParagraphIndex, clip, fitResult, isBlankText, preview } from "../../executor/word/common.js";
import { attempt, type WpsObject } from "../api.js";
import { selectionRange } from "./anchor.js";
import { document, loadParagraphs, paragraphAt, paragraphCount, plainText, rangeAt, setNormalStyle } from "./model.js";
import { deleteRun } from "./edit.js";

/* -------------------------------------------------------------------------- */
/* Content controls                                                            */
/* -------------------------------------------------------------------------- */

/** `WdContentControlType.wdContentControlRichText`. */
const RICH_TEXT = 0;

function controls(): WpsObject[] {
  const all = document().ContentControls;
  const list: WpsObject[] = [];
  for (let i = 1; i <= Number(all.Count); i++) list.push(all.Item(i));
  return list;
}

const TYPE_NAME: Record<number, string> = { 0: "RichText", 1: "PlainText", 2: "Picture", 3: "ComboBox", 4: "DropDownList", 6: "DatePicker", 7: "Group", 8: "CheckBox" };
const describeControl = (c: WpsObject) => ({ id: String(c.ID), tag: String(c.Tag ?? ""), title: String(c.Title ?? ""), type: TYPE_NAME[Number(c.Type)] ?? String(c.Type), text: clip(plainText(attempt(() => c.Range.Text, "")), 300).text });

export async function manageContentControls(input: ManageContentControlsInput): Promise<unknown> {
  if (input.operation === "list") {
    const rows = controls().map(describeControl);
    return fitResult(rows.length, (n) => ({ total: rows.length, controls: rows.slice(0, n), truncated: n < rows.length }));
  }
  if (input.operation === "insert") {
    const control = document().ContentControls.Add(RICH_TEXT, selectionRange());
    if (input.tag !== undefined) control.Tag = input.tag;
    if (input.title !== undefined) control.Title = input.title;
    if (input.text !== undefined) control.Range.Text = input.text;
    const described = describeControl(control);
    return { summary: `Inserted content control “${input.title ?? input.tag}”`, id: described.id, tag: described.tag, title: described.title, type: described.type };
  }
  const found = controls().filter((c) => (input.tag !== undefined ? String(c.Tag) === input.tag : String(c.Title) === input.title));
  const label = input.tag !== undefined ? `tag “${input.tag}”` : `title “${input.title}”`;
  if (found.length === 0) throw new ToolFailure("range_not_found", `No content control with ${label}. Use operation list to see the controls in the document.`);
  if (input.operation === "set_text") {
    for (const control of found) control.Range.Text = input.text!;
    return { summary: `Filled ${found.length} content control${found.length === 1 ? "" : "s"} with ${label}`, updated: found.length, text: clip(input.text!, 200).text };
  }
  // delete: the control goes, what is inside it stays.
  for (const control of [...found].reverse()) control.Delete(false);
  return { summary: `Removed ${found.length} content control${found.length === 1 ? "" : "s"} with ${label} (their text was kept)`, deleted: found.length };
}

/* -------------------------------------------------------------------------- */
/* Pictures                                                                    */
/* -------------------------------------------------------------------------- */

const MAX_LISTED = 200;
/** Without a size a picture is at most this big: the text column of a normal page (6.5 in) and about the height of one. */
const DEFAULT_LIMIT: Size = { width: 468, height: 648 };

function pictures(): WpsObject[] {
  const all = document().InlineShapes;
  const list: WpsObject[] = [];
  for (let i = 1; i <= Number(all.Count); i++) list.push(all.Item(i));
  return list;
}

/** insert_image in Writer: an inline picture in a paragraph of its own, from the file the bridge wrote. */
export async function insertImage(input: ResolvedInsertImageInput & { imagePath?: string }): Promise<unknown> {
  if (!input.imagePath) throw new ToolFailure("invalid_arguments", "the picture did not reach the task pane as a file; this WPS pane needs the bridge to hand it files");
  const total = paragraphCount();
  const after = input.after_paragraph;
  if (after !== undefined) assertParagraphIndex(after, total, "after_paragraph");

  // A new paragraph takes the look of its neighbour (a heading, a list item); a picture belongs in a plain one.
  // An empty document already has one blank paragraph: use it instead of leaving it empty above the picture.
  const emptyDocument = total === 1 && isBlankText(loadParagraphs({ structure: false })[0]!.text);
  let holderIndex: number;
  if (emptyDocument && after === undefined) holderIndex = 0;
  else if (after !== undefined) { paragraphAt(after).Range.InsertParagraphAfter(); holderIndex = after + 1; }
  else { document().Content.InsertParagraphAfter(); holderIndex = total; }
  const holder = paragraphAt(holderIndex);
  setNormalStyle(holder);
  const at = Number(holder.Range.Start);
  const picture = document().InlineShapes.AddPicture(input.imagePath, false, true, rangeAt(at, at));

  const own: Size = Number(picture.Width) > 0 && Number(picture.Height) > 0 ? { width: Number(picture.Width), height: Number(picture.Height) } : naturalSize(input) ?? { width: 0, height: 0 };
  const size = fitImage(own, { width: input.width, height: input.height }, DEFAULT_LIMIT);
  picture.LockAspectRatio = false;
  picture.Width = size.width;
  picture.Height = size.height;
  picture.LockAspectRatio = true;
  if (input.alt_text) picture.AlternativeText = input.alt_text;

  const where = after !== undefined ? `after paragraph ${after}` : emptyDocument ? "in the empty document" : "at the end";
  return {
    summary: `Inserted a picture ${where} (${input.sourceLabel})`,
    paragraph_index: holderIndex,
    width: size.width,
    height: size.height,
    source: input.sourceLabel,
    ...(input.name ? { note: "Word pictures have no name; `name` was ignored." } : {}),
  };
}

/** manage_doc_pictures: list, resize / describe, or delete the inline pictures of the body. */
export async function manageDocPictures(input: ManageDocPicturesInput): Promise<unknown> {
  const items = pictures();
  if (input.operation === "list") {
    const shown = items.slice(0, MAX_LISTED);
    return {
      count: items.length,
      pictures: shown.map((picture, i) => ({
        picture_index: i,
        width: Math.round(Number(picture.Width) * 100) / 100,
        height: Math.round(Number(picture.Height) * 100) / 100,
        alt_text: String(picture.AlternativeText ?? ""),
        paragraph_text: preview(plainText(attempt(() => picture.Range.Paragraphs.Item(1).Range.Text, "")), 80),
      })),
      ...(items.length > MAX_LISTED ? { note: `Only the first ${MAX_LISTED} of ${items.length} pictures are listed.` } : {}),
    };
  }
  const index = input.picture_index!;
  const picture = items[index];
  if (!picture) throw new ToolFailure("invalid_arguments", `picture_index ${index} is outside the document, which has ${items.length} picture${items.length === 1 ? "" : "s"}; list them first`);

  if (input.operation === "delete") {
    // A picture alone in its paragraph (as insert_image puts it) takes that paragraph with it, instead of leaving it empty.
    // A table cell keeps its paragraph: deleting it would break the cell.
    const paragraph = picture.Range.Paragraphs.Item(1);
    const text = plainText(paragraph.Range.Text);
    const inTable = attempt(() => Boolean(paragraph.Range.Information(12)), false);
    const alone = isBlankText(text.replace(/\u0001/g, "")) && Number(paragraph.Range.InlineShapes.Count) === 1 && !inTable;
    const start = Number(paragraph.Range.Start);
    picture.Delete();
    if (alone) {
      const all = loadParagraphs({ structure: false });
      const at = all.findIndex((p) => p.start === start);
      if (at !== -1 && all[at]!.text === "") deleteRun(at, at, all);
    }
    return {
      summary: `Deleted picture ${index}${alone ? " and its empty paragraph" : ""}`,
      deleted: index,
      remaining: items.length - 1,
      ...(alone ? { removed_empty_paragraph: true } : {}),
      note: alone ? "Indexes of later pictures and paragraphs have shifted." : "Indexes of later pictures have shifted.",
    };
  }

  let size: Size = { width: Number(picture.Width), height: Number(picture.Height) };
  if (input.width !== undefined || input.height !== undefined) {
    size = fitImage(size, { width: input.width, height: input.height });
    picture.LockAspectRatio = false;
    picture.Width = size.width;
    picture.Height = size.height;
    picture.LockAspectRatio = true;
  }
  if (input.alt_text !== undefined) picture.AlternativeText = input.alt_text;
  const changed = [input.width !== undefined || input.height !== undefined ? `resized to ${size.width} x ${size.height} pt` : "", input.alt_text !== undefined ? "set its alt text" : ""].filter(Boolean).join(" and ");
  return { summary: `Picture ${index}: ${changed}`, picture_index: index, width: size.width, height: size.height, ...(input.alt_text !== undefined ? { alt_text: input.alt_text } : {}) };
}
