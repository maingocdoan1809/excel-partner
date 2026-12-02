import type { CollapseBlankParagraphsInput, EditDocListInput } from "../../../../protocol/src/index.js";
import { ToolFailure } from "../../executor/common.js";
import { assertParagraphIndex, isBlankText } from "../../executor/word/common.js";
import { attempt } from "../api.js";
import { deleteRun, insertNextTo } from "./edit.js";
import { loadParagraphs, paragraphAt, rangeAt, setNormalStyle } from "./model.js";

interface ListEntry { text: string; level: number }

export async function editDocList(input: EditDocListInput): Promise<unknown> {
  const entries: ListEntry[] = input.items.map((item) => {
    const text = typeof item === "string" ? item : item.text;
    const level = typeof item === "string" ? 0 : (item.level ?? 0);
    return { text: text.replace(/[\r\n\u000b]+/g, " ").trim(), level };
  }).filter((e) => e.text.length > 0);
  if (entries.length === 0) throw new ToolFailure("invalid_arguments", "items has no text to insert.");

  const all = loadParagraphs();
  const after = input.after_paragraph;
  if (after !== undefined) assertParagraphIndex(after, all.length, "after_paragraph");
  const firstIndex = after !== undefined ? after + 1 : all.length;
  const neighbour = all[after ?? all.length - 1]!;
  insertNextTo(neighbour, entries.map((entry) => entry.text), "after");

  // The new paragraphs copy the look of the one they follow; a list belongs on plain ones.
  for (let i = 0; i < entries.length; i++) setNormalStyle(paragraphAt(firstIndex + i));
  const first = paragraphAt(firstIndex);
  const block = rangeAt(Number(first.Range.Start), Number(paragraphAt(firstIndex + entries.length - 1).Range.End));
  if (input.operation === "numbered") block.ListFormat.ApplyNumberDefault(); else block.ListFormat.ApplyBulletDefault();
  entries.forEach((entry, i) => { if (entry.level > 0) paragraphAt(firstIndex + i).Range.ListFormat.ListLevelNumber = entry.level + 1; });
  return {
    summary: `Inserted a ${input.operation} list of ${entries.length} item${entries.length === 1 ? "" : "s"}`,
    items: entries.length,
    first_paragraph_index: firstIndex,
    ...(after !== undefined ? { after_paragraph: after } : {}),
    method: "list_api",
  };
}

const DELETE_FROM_END = (indexes: number[]): number[] => [...indexes].sort((a, b) => b - a);

export async function collapseBlankParagraphs(input: CollapseBlankParagraphsInput): Promise<unknown> {
  const max = input.max ?? 1;
  const previewOnly = input.preview ?? false;
  const items = loadParagraphs();
  // Blank means only spaces, tabs, line ends and non-breaking spaces; a page or section break (\f) is not blank.
  const textBlank = items.map((p) => !p.inTable && isBlankText(p.text) && !p.text.includes("\f"));

  const runsOf = (blank: boolean[]): Array<{ start: number; end: number }> => {
    const runs: Array<{ start: number; end: number }> = [];
    for (let i = 0; i < blank.length; i++) {
      if (!blank[i]) continue;
      let j = i;
      while (j + 1 < blank.length && blank[j + 1]) j++;
      runs.push({ start: i, end: j });
      i = j;
    }
    return runs;
  };

  // A paragraph that only looks empty may hold a picture or a content control: check just the ones in runs that could shrink.
  const candidates = runsOf(textBlank).filter((r) => r.end - r.start + 1 > max).flatMap((r) => Array.from({ length: r.end - r.start + 1 }, (_, k) => r.start + k));
  const holdsObject = new Set(candidates.filter((i) => {
    const range = rangeAt(items[i]!.start, items[i]!.end);
    return attempt(() => Number(range.InlineShapes.Count) > 0 || Number(range.ShapeRange?.Count ?? 0) > 0 || Number(range.ContentControls?.Count ?? 0) > 0, false);
  }));
  const blank = textBlank.map((b, i) => b && !holdsObject.has(i));

  const lastIndex = items.length - 1;
  const toDelete: number[] = [];
  const runs: Array<{ start_index: number; length: number; removed: number }> = [];
  for (const run of runsOf(blank)) {
    const length = run.end - run.start + 1;
    if (length <= max) continue;
    // Keep the first `max` of a run; in the run that ends the document keep the last `max`, because the final paragraph cannot be deleted.
    const first = run.end === lastIndex ? run.start : run.start + max;
    const doomed = Array.from({ length: length - max }, (_, k) => first + k).filter((i) => i !== lastIndex);
    if (doomed.length === 0) continue;
    toDelete.push(...doomed);
    runs.push({ start_index: run.start, length, removed: doomed.length });
  }

  if (!previewOnly) for (const i of DELETE_FROM_END(toDelete)) deleteRun(i, i, items); // from the end, so earlier indexes stay valid
  const verb = previewOnly ? "Would remove" : "Removed";
  return {
    summary: toDelete.length === 0
      ? `No runs of blank paragraphs longer than ${max}`
      : `${verb} ${toDelete.length} blank paragraph${toDelete.length === 1 ? "" : "s"} in ${runs.length} run${runs.length === 1 ? "" : "s"} (keeping ${max} per run)`,
    preview: previewOnly,
    ...(previewOnly ? { would_remove: toDelete.length } : { removed: toDelete.length }),
    runs: runs.slice(0, 50),
    runs_truncated: runs.length > 50 ? true : undefined,
    paragraphs_before: items.length,
    kept_because_not_empty: holdsObject.size,
    ...(!previewOnly && toDelete.length > 0 ? { note: "Paragraph indexes have shifted; read the outline again before using old indexes." } : {}),
  };
}
