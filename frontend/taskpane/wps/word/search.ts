import type { ParagraphInfo } from "./model.js";

export interface Match {
  /** 1-based, in document order: the number `edit_doc_text` takes as `occurrence`. */
  occurrence: number;
  paragraphIndex: number;
  style: string;
  /** Character positions of the match in the document. */
  start: number;
  end: number;
  /** What matched, as the tools show text (`\n` between paragraphs). */
  text: string;
  context: string;
}

function escapeRegExp(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

/** `\r\n`, `\r` and a line break all read as `\n` in the tools. */
function lineBreaks(text: string): string {
  return text.replace(/\r\n|\r|\u000b/g, "\n");
}

/**
 * Find a text in the paragraphs. The paragraphs are laid end to end with `\n` where a paragraph mark is, so a text may span paragraphs,
 * and a position in that text is a position in the document. Occurrences are counted over the whole body, as Word counts them.
 */
export function findMatches(paragraphs: readonly ParagraphInfo[], query: string, options: { matchCase: boolean; wholeWord?: boolean }): Match[] {
  const wanted = lineBreaks(query);
  const pattern = escapeRegExp(wanted);
  const regex = new RegExp(options.wholeWord ? `(?<![\\p{L}\\p{N}_])${pattern}(?![\\p{L}\\p{N}_])` : pattern, options.matchCase ? "gu" : "giu");
  // `starts[i]` is where paragraph i's text starts in `joined`.
  const starts: number[] = [];
  let joined = "";
  paragraphs.forEach((paragraph, i) => {
    starts.push(i === 0 ? 0 : joined.length + 1);
    joined += i === 0 ? paragraph.text : `\n${paragraph.text}`;
  });

  /** The paragraph that holds this character of `joined` (a separator belongs to the paragraph it ends). */
  const paragraphOf = (at: number): number => {
    let low = 0;
    let high = paragraphs.length - 1;
    while (low < high) {
      const mid = Math.ceil((low + high) / 2);
      if (starts[mid]! <= at) low = mid;
      else high = mid - 1;
    }
    return low;
  };

  const matches: Match[] = [];
  for (const found of joined.matchAll(regex)) {
    const at = found.index ?? 0;
    const length = found[0].length;
    if (length === 0) continue;
    const first = paragraphOf(at);
    const last = paragraphOf(at + length - 1);
    const startPara = paragraphs[first]!;
    const endPara = paragraphs[last]!;
    const start = startPara.start + (at - starts[first]!);
    // The last character may be the separator, which stands for the paragraph's own mark.
    const end = endPara.start + (at + length - starts[last]!);
    const from = Math.max(0, at - 60);
    const snippet = joined.slice(from, at + length + 60).replace(/\n/g, " ⏎ ");
    matches.push({
      occurrence: matches.length + 1,
      paragraphIndex: startPara.index,
      style: startPara.style,
      start,
      end,
      text: found[0],
      context: `${from > 0 ? "…" : ""}${snippet}${at + length + 60 < joined.length ? "…" : ""}`,
    });
  }
  return matches;
}

/** Whether the text WPS reports for a range is the text that was matched. */
export function sameText(rangeText: unknown, expected: string): boolean {
  return lineBreaks(String(rangeText ?? "")) === expected;
}
