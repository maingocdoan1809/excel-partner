import type {
  InsertBookmarkInput, InsertFieldInput, InsertFootnoteInput, InsertHyperlinkInput, InsertTocInput, UpdateFieldsInput, UpdateTocInput,
} from "../../../../protocol/src/index.js";
import { ToolFailure } from "../../executor/common.js";
import { assertParagraphIndex, clip, preview } from "../../executor/word/common.js";
import { attempt, type WpsObject } from "../api.js";
import { anchorRange, selectionRange } from "./anchor.js";
import { document, paragraphAt, paragraphCount, plainText, rangeAt } from "./model.js";

/** The Office tools' kinds of field, as the code Writer's field instruction starts with. */
const FIELD_CODE = {
  Page: "PAGE", NumPages: "NUMPAGES", Date: "DATE", Time: "TIME", Author: "AUTHOR", Title: "TITLE", FileName: "FILENAME",
  Seq: "SEQ", Ref: "REF", PageRef: "PAGEREF", StyleRef: "STYLEREF", DocProperty: "DOCPROPERTY",
} as const;
const FIELDS_NEEDING_TEXT: ReadonlySet<string> = new Set(["Seq", "Ref", "PageRef", "StyleRef", "DocProperty"]);
/** `WdFieldType.wdFieldEmpty`: the type comes from the instruction text. */
const FIELD_EMPTY = -1;

function fieldItems(): WpsObject[] {
  const fields = document().Fields;
  const list: WpsObject[] = [];
  for (let i = 1; i <= Number(fields.Count); i++) list.push(fields.Item(i));
  return list;
}

/** The place the person's cursor is, or the end of the body, as an empty range. */
function collapsedAt(location: "selection" | "end"): WpsObject {
  if (location === "end") {
    const end = Number(document().Content.End) - 1;
    return rangeAt(end, end);
  }
  const selection = selectionRange();
  return rangeAt(Number(selection.Start), Number(selection.Start));
}

export async function insertField(input: InsertFieldInput): Promise<unknown> {
  if (FIELDS_NEEDING_TEXT.has(input.field_type) && !input.text) {
    throw new ToolFailure("invalid_arguments", `A ${input.field_type} field needs text: ${input.field_type === "Ref" || input.field_type === "PageRef" ? "the bookmark name" : input.field_type === "Seq" ? "the sequence name, e.g. Figure" : input.field_type === "StyleRef" ? "the style name" : "the property name"}.`);
  }
  const location = input.location ?? "selection";
  const code = `${FIELD_CODE[input.field_type]}${input.text ? ` ${input.field_type === "StyleRef" ? `"${input.text}"` : input.text}` : ""}`;
  const field = document().Fields.Add(collapsedAt(location), FIELD_EMPTY, code, false);
  let updateNote: string | undefined;
  try { field.Update(); } catch { updateNote = "The field was inserted but could not be refreshed; use update_fields."; }
  return {
    summary: `Inserted a ${input.field_type} field${location === "end" ? " at the end" : ""}`,
    field_type: input.field_type,
    code: clip(plainText(attempt(() => field.Code.Text, code)).trim(), 200).text,
    result: clip(plainText(attempt(() => field.Result.Text, "")), 200).text,
    ...(updateNote ? { note: updateNote } : {}),
  };
}

export async function updateFields(_input: UpdateFieldsInput): Promise<unknown> {
  const items = fieldItems();
  let failed = 0;
  for (const field of items) { try { field.Update(); } catch { failed++; } }
  return {
    summary: items.length === 0 ? "The document body has no fields" : `Updated ${items.length - failed} of ${items.length} field${items.length === 1 ? "" : "s"}`,
    fields: items.length,
    updated: items.length - failed,
    failed,
    scope: "body",
  };
}

/* -------------------------------------------------------------------------- */
/* Table of contents                                                           */
/* -------------------------------------------------------------------------- */

const tocCount = (): number => Number(attempt(() => document().TablesOfContents.Count, 0));

export async function insertToc(input: InsertTocInput): Promise<unknown> {
  const levels = input.levels ?? 3;
  let range: WpsObject;
  if (input.after_paragraph !== undefined) {
    assertParagraphIndex(input.after_paragraph, paragraphCount(), "after_paragraph");
    paragraphAt(input.after_paragraph).Range.InsertParagraphAfter();
    const holder = paragraphAt(input.after_paragraph + 1).Range;
    range = rangeAt(Number(holder.Start), Number(holder.Start));
  } else {
    range = collapsedAt("selection");
  }
  // A TOC field lists the paragraphs that use Heading styles, with page numbers and links; \o sets the levels.
  const field = document().Fields.Add(range, FIELD_EMPTY, `TOC \\o "1-${levels}" \\h \\z \\u`, false);
  attempt(() => field.Update(), undefined);
  return {
    summary: `Inserted a table of contents (heading levels 1–${levels})`,
    levels,
    tables_of_contents: tocCount(),
    note: "It lists paragraphs using Heading styles; run update_toc after the headings change.",
  };
}

export async function updateToc(_input: UpdateTocInput): Promise<unknown> {
  const tocs = document().TablesOfContents;
  const count = Number(attempt(() => tocs.Count, 0));
  if (count === 0) throw new ToolFailure("range_not_found", "The document has no table of contents. Use insert_toc to add one.");
  for (let i = 1; i <= count; i++) tocs.Item(i).Update();
  return { summary: `Updated ${count} table${count === 1 ? "" : "s"} of contents`, updated: count, entries_refreshed: count };
}

/* -------------------------------------------------------------------------- */
/* Hyperlinks, bookmarks, footnotes                                             */
/* -------------------------------------------------------------------------- */

export async function insertHyperlink(input: InsertHyperlinkInput): Promise<unknown> {
  // `#name` is a place in this document (a bookmark): Writer takes it as the sub-address, with no address.
  const link = (anchor: WpsObject): void => {
    if (input.url.startsWith("#")) document().Hyperlinks.Add(anchor, "", input.url.slice(1));
    else document().Hyperlinks.Add(anchor, input.url);
  };
  let linkedText: string;
  if (input.anchor_text !== undefined) {
    link(anchorRange(input.anchor_text, input.occurrence ?? 1).range);
    linkedText = input.anchor_text;
  } else {
    const at = collapsedAt("selection");
    const start = Number(at.Start);
    at.InsertAfter(input.text);
    link(rangeAt(start, start + input.text.length));
    linkedText = input.text;
  }
  return { summary: `Linked “${preview(linkedText, 40)}” to ${preview(input.url, 60)}`, url: input.url, text: clip(linkedText, 200).text, method: "hyperlink_property" };
}

export async function insertBookmark(input: InsertBookmarkInput): Promise<unknown> {
  const range = input.anchor_text !== undefined ? anchorRange(input.anchor_text, input.occurrence ?? 1).range : selectionRange();
  const bookmarks = document().Bookmarks;
  const existing = attempt(() => Boolean(bookmarks.Exists(input.name)), false);
  bookmarks.Add(input.name, range);
  return {
    summary: `${existing ? "Moved" : "Added"} bookmark “${input.name}”${input.anchor_text ? ` on “${preview(input.anchor_text, 40)}”` : " at the selection"}`,
    name: input.name,
    ...(existing ? { replaced_existing: true, note: "A bookmark with this name already existed and was moved here." } : {}),
  };
}

export async function insertFootnote(input: InsertFootnoteInput): Promise<unknown> {
  const kind = input.kind ?? "footnote";
  const target = anchorRange(input.anchor_text, input.occurrence ?? 1);
  const after = rangeAt(target.end, target.end);
  // Notes.Add(Range, Reference, Text): the reference mark is automatic.
  (kind === "endnote" ? document().Endnotes : document().Footnotes).Add(after, undefined, input.text);
  return { summary: `Added a ${kind} after “${preview(input.anchor_text, 40)}”`, kind, anchor_text: clip(input.anchor_text, 200).text, matches: target.total, text: clip(input.text, 200).text };
}
