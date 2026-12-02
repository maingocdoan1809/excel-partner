import { ToolFailure } from "../../executor/common.js";
import { preview } from "../../executor/word/common.js";
import { attempt, wpsApp, type WpsObject } from "../api.js";
import { document, loadParagraphs, rangeAt } from "./model.js";
import { findMatches, sameText, type Match } from "./search.js";

export interface Anchor {
  /** The matched text as a range of the document. */
  range: WpsObject;
  /** How many places the text was found in. */
  total: number;
  start: number;
  end: number;
}

/** Writer's own search text: a line break of the tools is a paragraph mark (`^p`), and `^` itself is doubled. */
const findText = (text: string): string => text.replace(/\^/g, "^^").replace(/\r\n|\n/g, "^p");
/** The most hits one search walks through: after each, the search goes on from its end to the end of the body. */
const FIND_LIMIT = 10_000;

/**
 * The `occurrence`-th match of `text` by Writer's own Find. A paragraph with a field (a hyperlink, a date) holds its code in the document's
 * character positions but not in the text it reports, so positions worked out from texts drift there; Find knows where the text really is.
 */
export function findOccurrence(text: string, occurrence: number, matchCase: boolean): { start: number; end: number } | null {
  const body = document().Content;
  const bodyEnd = Number(body.End);
  const range = document().Range(Number(body.Start), bodyEnd);
  const find = range.Find;
  find.ClearFormatting?.();
  find.Text = findText(text);
  find.MatchCase = matchCase;
  find.Forward = true;
  find.Wrap = 0; // wdFindStop: the search ends at the end of the range
  for (let n = 1; n <= FIND_LIMIT; n++) {
    if (!find.Execute()) return null;
    if (n === occurrence) return { start: Number(range.Start), end: Number(range.End) };
    range.SetRange(Number(range.End), bodyEnd);
  }
  return null;
}

/**
 * The range of a match found in the paragraph texts. The positions are used when the document holds that very text there; otherwise (a
 * field, hidden text) Writer's Find locates the same occurrence, and when that fails too the text is left alone.
 */
export function locateMatch(match: Match, matchCase: boolean): WpsObject {
  const range = rangeAt(match.start, match.end);
  if (sameText(range.Text, match.text)) return range;
  const found = attempt(() => findOccurrence(match.text, match.occurrence, matchCase), null);
  if (found) {
    const viaFind = rangeAt(found.start, found.end);
    if (sameText(viaFind.Text, match.text)) return viaFind;
  }
  throw new ToolFailure("office_error", `The text at paragraph ${match.paragraphIndex} could not be located safely (it holds a field or hidden text). Nothing was changed there; select the text and do it by hand.`);
}

/**
 * The place a tool names by its text: the `occurrence`-th match of `text` in the body (case-sensitive, as the Office tools' anchors are).
 * A text that is not there, or has fewer matches than asked, is reported with what was found.
 */
export function anchorRange(text: string, occurrence: number, what = "anchor_text"): Anchor {
  const found = findMatches(loadParagraphs({ structure: false }), text, { matchCase: true });
  if (found.length === 0) throw new ToolFailure("range_not_found", `${what} “${preview(text, 80)}” was not found in the document (the match is case-sensitive). Search for a shorter piece with search_doc_text.`);
  if (occurrence > found.length) throw new ToolFailure("invalid_arguments", `occurrence ${occurrence} does not exist: “${preview(text, 80)}” appears ${found.length} time${found.length === 1 ? "" : "s"}.`);
  const match = found[occurrence - 1]!;
  const range = locateMatch(match, true);
  return { range, total: found.length, start: Number(range.Start), end: Number(range.End) };
}

/** `WdStoryType.wdMainTextStory`. */
const MAIN_TEXT = 1;

/**
 * The selection as a range (collapsed when it is only a cursor). When the cursor is not in the body (it is in a footnote, a header or a text
 * box, where positions mean something else) the end of the body stands in, so a tool never writes into the wrong place.
 */
export function selectionRange(): WpsObject {
  const selection = wpsApp().Selection;
  if (attempt(() => Number(selection.StoryType) === MAIN_TEXT, true)) return selection.Range;
  const end = Number(document().Content.End) - 1;
  return rangeAt(end, end);
}
