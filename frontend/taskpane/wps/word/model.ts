import { ToolFailure } from "../../executor/common.js";
import { headingLevelOf } from "../../executor/word/paragraphs.js";
import { attempt, wpsPaneDocument, type WpsObject } from "../api.js";

/** The VBA constants WPS Writer shares with Word (it does not export them to the page). */
export const WD = {
  withinTable: 12, bodyTextOutline: 10, normalStyle: -1,
  listNone: 0,
} as const;

export const document = (): WpsObject => wpsPaneDocument.document("word");

export interface ParagraphInfo {
  /** 0-based position among the paragraphs of the body, table cells included (the position Word's own tools use). */
  index: number;
  /** Character position of the paragraph in the document, and of the end of its mark. */
  start: number;
  end: number;
  /** The text without its paragraph mark (and without a table cell's end mark). Line breaks are `\n`, one character each, so offsets match the document. */
  text: string;
  style: string;
  headingLevel: number | null;
  inTable: boolean;
  listItem: boolean;
}

/** Writer answers a style as an object, or as its name. */
export function styleNameOf(style: unknown): string {
  if (style === null || style === undefined) return "";
  if (typeof style === "string") return style;
  const named = style as { NameLocal?: unknown; Name?: unknown };
  return String(named.NameLocal ?? named.Name ?? "");
}

/** The text of a paragraph or range as the tools show it: no end mark, `\n` for a line break. Same length as in the document. */
export function plainText(raw: unknown): string {
  return String(raw ?? "").replace(/[\r\u0007]+$/, "").replace(/\u000b/g, "\n");
}

export function paragraphCount(): number {
  return Number(document().Paragraphs.Count);
}

/** Every body paragraph with what the read tools need. `structure: false` skips the table and list questions (each one crosses into WPS). */
export function loadParagraphs(options: { structure?: boolean } = {}): ParagraphInfo[] {
  const paragraphs = document().Paragraphs;
  const count = Number(paragraphs.Count);
  const info: ParagraphInfo[] = [];
  for (let i = 1; i <= count; i++) {
    const paragraph = paragraphs.Item(i);
    const range = paragraph.Range;
    const style = styleNameOf(attempt(() => paragraph.Style, ""));
    const outline = attempt(() => Number(paragraph.OutlineLevel), WD.bodyTextOutline);
    const headingLevel = outline >= 1 && outline <= 9 ? outline : headingLevelOf(style, undefined);
    info.push({
      index: i - 1,
      start: Number(range.Start),
      end: Number(range.End),
      text: plainText(range.Text),
      style,
      headingLevel,
      inTable: options.structure === false ? false : attempt(() => Boolean(range.Information(WD.withinTable)), false),
      listItem: options.structure === false ? false : attempt(() => Number(range.ListFormat.ListType) !== WD.listNone, false),
    });
  }
  return info;
}

/** A range of the body by character positions. */
export function rangeAt(start: number, end: number): WpsObject {
  return document().Range(start, end);
}

export function paragraphAt(index: number): WpsObject {
  return document().Paragraphs.Item(index + 1);
}

/** Give a paragraph a style by its name; a name the document does not have is reported, not guessed. */
export function setStyle(paragraph: WpsObject, name: string): void {
  let style: WpsObject;
  try { style = document().Styles.Item(name); } catch { style = null; }
  if (!style) throw new ToolFailure("range_not_found", `The document has no style named “${name}”.`);
  paragraph.Style = style;
}

/** Back to the plain body style (what a new line after a heading should be). */
export function setNormalStyle(paragraph: WpsObject): void {
  try { paragraph.Style = document().Styles.Item(WD.normalStyle); } catch { setStyle(paragraph, "Normal"); }
}

/** Whether the document records edits as tracked changes now. */
export function isTracking(): boolean {
  return attempt(() => Boolean(document().TrackRevisions), false);
}

/** Turn Track Changes on for an edit that asked for it. True when it was off before (it is left on, so the person sees it). */
export function startTracking(track: boolean): boolean {
  if (!track) return false;
  const wasOff = !isTracking();
  document().TrackRevisions = true;
  return wasOff;
}

/** The text to put in a document: a line break of the tools is a paragraph mark there. */
export function toDocumentText(text: string): string {
  return text.replace(/\r\n?|\n/g, "\r");
}
