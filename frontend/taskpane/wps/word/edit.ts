import type { EditDocParagraphsInput, EditDocTextInput } from "../../../../protocol/src/index.js";
import { ToolFailure } from "../../executor/common.js";
import { assertParagraphIndex, clip, preview, TRACKED_DELETE_NOTE } from "../../executor/word/common.js";
import { expandParagraphs } from "../../executor/word/edit.js";
import {
  isTracking, loadParagraphs, paragraphAt, rangeAt, setNormalStyle, setStyle, startTracking, toDocumentText, type ParagraphInfo,
} from "./model.js";
import { locateMatch } from "./anchor.js";
import { findMatches, type Match } from "./search.js";

/* edit_doc_text */

function replaceMatch(match: Match, newText: string, matchCase: boolean): void {
  // Where the text really is, even in a paragraph with a field; if WPS holds something else there, stop instead of cutting the wrong text.
  const range = locateMatch(match, matchCase);
  if (newText === "") range.Delete();
  else range.Text = toDocumentText(newText);
}

export async function editDocText(input: EditDocTextInput): Promise<unknown> {
  const track = input.track === true;
  const matchCase = input.match_case ?? true;
  const occurrence = input.occurrence ?? 1;
  const all = input.all ?? false;
  const found = findMatches(loadParagraphs({ structure: false }), input.old_text, { matchCase });
  if (found.length === 0) {
    throw new ToolFailure("range_not_found", `“${preview(input.old_text, 80)}” was not found in the document${matchCase ? " (the match is case-sensitive)" : ""}. Search for a shorter piece with search_doc_text.`);
  }
  if (!all && occurrence > found.length) {
    throw new ToolFailure("invalid_arguments", `occurrence ${occurrence} does not exist: “${preview(input.old_text, 80)}” appears ${found.length} time${found.length === 1 ? "" : "s"}.`);
  }
  const targets = all ? found : [found[occurrence - 1]!];
  const turnedOn = startTracking(track);
  // From the end of the document backwards, so that a change never moves a match that is still to come.
  for (const match of [...targets].reverse()) replaceMatch(match, input.new_text, matchCase);
  const replaced = targets.length;
  const others = all ? 0 : found.length - 1;
  return {
    summary: `${input.new_text === "" ? "Deleted" : "Replaced"} ${replaced} match${replaced === 1 ? "" : "es"}: “${preview(input.old_text, 40)}”${input.new_text === "" ? "" : ` → “${preview(input.new_text, 40)}”`}${track ? " (tracked)" : ""}`,
    replaced,
    matches: found.length,
    ...(all ? {} : { occurrence }),
    ...(others > 0 ? { note: `The text appears ${found.length} times; only occurrence ${occurrence} was changed. Pass occurrence or all to change others.` } : {}),
    tracked: track ? true : undefined,
    ...(turnedOn ? { track_changes_left_on: true } : {}),
    old_text: clip(input.old_text, 200).text,
    new_text: clip(input.new_text, 200).text,
  };
}

/* edit_doc_paragraphs */

interface NewParagraph { text: string; style?: string }

/** Paragraphs inside a table are changed with edit_table, never by index here. */
function refuseTables(paragraphs: readonly ParagraphInfo[], first: number): void {
  const inTable = paragraphs.findIndex((p) => p.inTable);
  if (inTable !== -1) throw new ToolFailure("invalid_arguments", `paragraph ${first + inTable} is inside a table; change table cells with edit_table`);
}

/** The text of a paragraph without its mark. */
function textRange(p: ParagraphInfo) {
  return rangeAt(p.start, p.end - 1);
}

function setText(p: ParagraphInfo, text: string): void {
  const range = textRange(p);
  if (text === "") { if (p.end - 1 > p.start) range.Delete(); } else range.Text = text;
}

/**
 * Remove paragraphs `first..last` (0-based, in a row) with their marks. The last paragraph of a document has no mark to take with it:
 * when the run reaches it, the mark before the run goes instead, and a document left with nothing keeps one empty paragraph.
 */
export function deleteRun(first: number, last: number, all: readonly ParagraphInfo[]): void {
  if (last < all.length - 1) { rangeAt(all[first]!.start, all[last]!.end).Delete(); return; }
  const from = first === 0 ? all[0]!.start : all[first - 1]!.end - 1;
  const to = all[last]!.end - 1;
  if (to > from) rangeAt(from, to).Delete();
}

/**
 * Insert paragraphs next to one by writing their text and marks into the document. Every mark copies the look of the paragraph it is typed
 * in, so the new ones look like `neighbour`: after it, the new marks go in front of the neighbour's own mark; before it, in front of its text.
 */
export function insertNextTo(neighbour: ParagraphInfo, texts: readonly string[], place: "after" | "before"): void {
  const joined = texts.map(toDocumentText);
  const position = place === "after" ? neighbour.end - 1 : neighbour.start;
  const text = place === "after" ? joined.map((t) => `\r${t}`).join("") : joined.map((t) => `${t}\r`).join("");
  rangeAt(position, position).InsertAfter(text);
}

export async function editDocParagraphs(input: EditDocParagraphsInput): Promise<unknown> {
  const track = input.track === true;
  const fresh = expandParagraphs(input.paragraphs) as NewParagraph[];
  const all = loadParagraphs();
  const total = all.length;
  const tracked = track ? { tracked: true } : {};

  if (input.operation === "insert") {
    const at = input.paragraph_index;
    if (at !== undefined) assertParagraphIndex(at, total);
    const before = at !== undefined && input.position === "before";
    const neighbour = all[at ?? total - 1]!;
    refuseTables([neighbour], at ?? total - 1);
    const turnedOn = startTracking(track);
    const first = at === undefined ? total : before ? at : at + 1;
    insertNextTo(neighbour, fresh.map((p) => p.text), before ? "before" : "after");
    // A new line after a heading or a list item would copy it; it is body text unless a style was asked for.
    for (let i = 0; i < fresh.length; i++) {
      const paragraph = paragraphAt(first + i);
      if (fresh[i]!.style) setStyle(paragraph, fresh[i]!.style!);
      else if (neighbour.headingLevel !== null || neighbour.listItem) setNormalStyle(paragraph);
    }
    const where = at === undefined ? "at the end" : `${before ? "before" : "after"} paragraph ${at}`;
    return {
      summary: `Inserted ${fresh.length} paragraph${fresh.length === 1 ? "" : "s"} ${where}: “${preview(fresh[0]!.text, 40)}”`,
      first_paragraph_index: first,
      last_paragraph_index: first + fresh.length - 1,
      inserted: fresh.length,
      ...tracked,
      ...(turnedOn ? { track_changes_left_on: true } : {}),
      note: "Indexes of the paragraphs after these have shifted.",
    };
  }

  const start = input.paragraph_index!;
  const count = input.count ?? 1;
  assertParagraphIndex(start, total);
  if (start + count > total) {
    throw new ToolFailure("invalid_arguments", `count ${count} from paragraph ${start} runs past the end of the document, which has ${total} paragraphs (0..${total - 1})`);
  }
  const targets = all.slice(start, start + count);
  refuseTables(targets, start);
  const turnedOn = startTracking(track);
  const leftOn = turnedOn ? { track_changes_left_on: true } : {};
  const deletesTracked = track || (input.operation === "delete" || fresh.length < count ? isTracking() : false);

  if (input.operation === "delete") {
    deleteRun(start, start + count - 1, all);
    return {
      summary: `Deleted ${count} paragraph${count === 1 ? "" : "s"} from paragraph ${start}`,
      deleted: count,
      ...(deletesTracked ? { tracked: true } : {}),
      ...leftOn,
      note: deletesTracked ? TRACKED_DELETE_NOTE : "Indexes after these have shifted. The last paragraph of a document cannot be removed, only emptied.",
    };
  }

  // replace: from the end backwards, so the positions read above stay right for what is still to be done.
  const kept = Math.min(count, fresh.length);
  if (count > kept) deleteRun(start + kept, start + count - 1, all);
  if (fresh.length > kept) {
    // The text of the last kept paragraph changes below, so the new ones go in first, in front of its mark.
    insertNextTo(targets[kept - 1]!, fresh.slice(kept).map((p) => p.text), "after");
  }
  for (let i = kept - 1; i >= 0; i--) setText(targets[i]!, toDocumentText(fresh[i]!.text));
  for (let i = 0; i < fresh.length; i++) {
    if (fresh[i]!.style) setStyle(paragraphAt(start + i), fresh[i]!.style!);
  }
  return {
    summary: `Replaced ${count} paragraph${count === 1 ? "" : "s"} from paragraph ${start} with ${fresh.length}: “${preview(fresh[0]!.text, 40)}”`,
    first_paragraph_index: start,
    last_paragraph_index: start + fresh.length - 1,
    replaced: kept,
    ...(fresh.length > count ? { inserted: fresh.length - count } : {}),
    ...(fresh.length < count ? { deleted: count - fresh.length } : {}),
    ...tracked,
    ...leftOn,
    ...(fresh.length < count && deletesTracked ? { note: TRACKED_DELETE_NOTE } : fresh.length !== count ? { note: "Indexes after these have shifted." } : {}),
  };
}
