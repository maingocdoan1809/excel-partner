import type { ApplyStyleInput, ManageHeadersFootersInput, SetPageLayoutInput } from "../../../../protocol/src/index.js";
import { ToolFailure } from "../../executor/common.js";
import { assertParagraphIndex, clip } from "../../executor/word/common.js";
import { attempt, wpsApp, type WpsObject } from "../api.js";
import { toColor } from "../color.js";
import { document, loadParagraphs, plainText, rangeAt, setStyle } from "./model.js";

/* -------------------------------------------------------------------------- */
/* apply_style                                                                 */
/* -------------------------------------------------------------------------- */

/** VBA's `WdParagraphAlignment`, `WdUnderline`, `WdLineSpacingRule` and `WdColorIndex`. */
const ALIGNMENT = { Left: 0, Centered: 1, Right: 2, Justified: 3 } as const;
const UNDERLINE = { None: 0, Single: 1, Double: 3 } as const;
const LINE_SPACING_EXACTLY = 4;
/** The sixteen highlight colours Writer has, as `[colour index, #RRGGBB]`. */
const HIGHLIGHTS: Array<[number, string]> = [
  [7, "#FFFF00"], [4, "#00FF00"], [3, "#00FFFF"], [5, "#FF00FF"], [2, "#0000FF"], [6, "#FF0000"], [9, "#000080"], [10, "#008080"],
  [11, "#008000"], [12, "#800080"], [13, "#800000"], [14, "#808000"], [16, "#808080"], [15, "#C0C0C0"], [1, "#000000"],
];

function nearestHighlight(hex: string): number {
  const channels = (value: string) => [1, 3, 5].map((at) => parseInt(value.slice(at, at + 2), 16));
  const wanted = channels(hex);
  let best = HIGHLIGHTS[0]![0], distance = Infinity;
  for (const [index, color] of HIGHLIGHTS) {
    const d = channels(color).reduce((sum, channel, i) => sum + (channel - wanted[i]!) ** 2, 0);
    if (d < distance) { distance = d; best = index; }
  }
  return best;
}

function setFont(range: WpsObject, font: NonNullable<ApplyStyleInput["font"]>): void {
  const f = range.Font;
  if (font.name !== undefined) f.Name = font.name;
  if (font.size !== undefined) f.Size = font.size;
  if (font.bold !== undefined) f.Bold = font.bold;
  if (font.italic !== undefined) f.Italic = font.italic;
  if (font.underline !== undefined) f.Underline = UNDERLINE[font.underline];
  if (font.color !== undefined) f.Color = toColor(font.color);
  if (font.highlight !== undefined) range.HighlightColorIndex = font.highlight === null ? 0 : nearestHighlight(font.highlight);
}

function setParagraphProps(range: WpsObject, input: ApplyStyleInput): void {
  const format = range.ParagraphFormat;
  if (input.alignment !== undefined) format.Alignment = ALIGNMENT[input.alignment];
  if (input.space_after !== undefined) format.SpaceAfter = input.space_after;
  if (input.space_before !== undefined) format.SpaceBefore = input.space_before;
  if (input.line_spacing !== undefined) { format.LineSpacingRule = LINE_SPACING_EXACTLY; format.LineSpacing = input.line_spacing; }
}

export async function applyStyle(input: ApplyStyleInput): Promise<unknown> {
  const target = input.target ?? "selection";
  const needsParagraphs = input.alignment !== undefined || input.space_after !== undefined || input.space_before !== undefined || input.line_spacing !== undefined;
  let affected = 0;
  if (target === "selection") {
    const selection = wpsApp().Selection;
    const text = plainText(selection.Range.Text);
    if (text === "" && input.font) {
      throw new ToolFailure("invalid_arguments", "The selection is only a cursor, so a font change would affect nothing. Select the text first, or use target=paragraphs with paragraph_index.");
    }
    if (input.style !== undefined) setStyle(selection.Range, input.style);
    if (input.font) setFont(selection.Range, input.font);
    if (needsParagraphs) setParagraphProps(selection.Range, input);
    affected = needsParagraphs ? Number(selection.Paragraphs.Count) : 1;
  } else {
    const all = loadParagraphs({ structure: false });
    const start = input.paragraph_index!;
    assertParagraphIndex(start, all.length);
    const chosen = all.slice(start, start + (input.count ?? 1));
    for (const info of chosen) {
      const range = rangeAt(info.start, info.end);
      if (input.style !== undefined) setStyle(range, input.style);
      if (input.font) setFont(rangeAt(info.start, Math.max(info.start, info.end - 1)), input.font);
      setParagraphProps(range, input);
    }
    affected = chosen.length;
  }
  const applied = [
    input.style !== undefined ? `style ${input.style}` : undefined,
    input.font ? `font (${Object.keys(input.font).join(", ")})` : undefined,
    input.alignment !== undefined ? `alignment ${input.alignment}` : undefined,
    input.space_before !== undefined || input.space_after !== undefined || input.line_spacing !== undefined ? "spacing" : undefined,
  ].filter((x): x is string => x !== undefined);
  return {
    summary: `Formatted ${target === "selection" ? "the selection" : `${affected} paragraph${affected === 1 ? "" : "s"} from ${input.paragraph_index}`}: ${applied.join(", ")}`,
    target,
    ...(target === "paragraphs" ? { paragraph_index: input.paragraph_index, paragraphs: affected } : { paragraphs: affected }),
    applied,
  };
}

/* -------------------------------------------------------------------------- */
/* Headers, footers, page layout                                                */
/* -------------------------------------------------------------------------- */

const HEADER_TEXT_LIMIT = 4000;
/** `WdHeaderFooterIndex`. */
const HEADER_KIND = { Primary: 1, FirstPage: 2, EvenPages: 3 } as const;

function sectionAt(index: number): { section: WpsObject; count: number } {
  const sections = document().Sections;
  const count = Number(sections.Count);
  if (index >= count) throw new ToolFailure("invalid_arguments", `section ${index} does not exist: the document has ${count} section${count === 1 ? "" : "s"} (0..${count - 1}).`);
  return { section: sections.Item(index + 1), count };
}

export async function manageHeadersFooters(input: ManageHeadersFootersInput): Promise<unknown> {
  const index = input.section ?? 0;
  const { section, count } = sectionAt(index);
  const part = input.part ?? "header";
  const type = input.type ?? "Primary";
  const holder = (part === "header" ? section.Headers : section.Footers).Item(HEADER_KIND[type]);
  const hint = type === "FirstPage" ? "A first-page header/footer only shows when “Different first page” is on for the section." : type === "EvenPages" ? "An even-page header/footer only shows when “Different odd & even pages” is on." : undefined;
  if (input.operation === "read") {
    const text = clip(plainText(holder.Range.Text), HEADER_TEXT_LIMIT);
    return { section: index, part, type, sections: count, text: text.text, truncated: text.truncated, ...(hint ? { note: hint } : {}) };
  }
  holder.Range.Text = input.text!;
  return { summary: `Set the ${type === "Primary" ? "" : `${type} `}${part} of section ${index}`, section: index, part, type, text: clip(input.text!, 200).text, ...(hint ? { note: hint } : {}) };
}

/** `WdPaperSize` and `WdOrientation`. */
const PAPER = { Letter: 2, Legal: 4, A3: 6, A4: 7 } as const;
const PAPER_NAME = new Map<number, string>(Object.entries(PAPER).map(([name, code]) => [code, name]));

export async function setPageLayout(input: SetPageLayoutInput): Promise<unknown> {
  const index = input.section ?? 0;
  const { section } = sectionAt(index);
  const setup = section.PageSetup;
  // Paper first, then orientation (it swaps width and height), then margins.
  if (input.paper !== undefined) setup.PaperSize = PAPER[input.paper];
  if (input.orientation !== undefined) setup.Orientation = input.orientation === "Landscape" ? 1 : 0;
  if (input.margins?.top !== undefined) setup.TopMargin = input.margins.top;
  if (input.margins?.bottom !== undefined) setup.BottomMargin = input.margins.bottom;
  if (input.margins?.left !== undefined) setup.LeftMargin = input.margins.left;
  if (input.margins?.right !== undefined) setup.RightMargin = input.margins.right;
  const applied = [input.paper && `paper ${input.paper}`, input.orientation && input.orientation.toLowerCase(), input.margins && "margins"].filter((x): x is string => Boolean(x));
  return {
    summary: `Page layout of section ${index}: ${applied.join(", ")}`,
    section: index,
    orientation: Number(setup.Orientation) === 1 ? "Landscape" : "Portrait",
    paper: PAPER_NAME.get(Number(attempt(() => setup.PaperSize, 0))) ?? "Custom",
    margins: { top: Number(setup.TopMargin), bottom: Number(setup.BottomMargin), left: Number(setup.LeftMargin), right: Number(setup.RightMargin) },
    page: { width: Number(setup.PageWidth), height: Number(setup.PageHeight) },
    unit: "points",
  };
}
