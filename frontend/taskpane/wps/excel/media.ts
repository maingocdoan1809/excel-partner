import type { InsertSheetsFromFileInput, ReadRangeImageInput, ResolvedInsertImageInput } from "../../../../protocol/src/index.js";
import { ToolFailure } from "../../executor/common.js";
import { centreIn, fitImage, naturalSize, type Box, type Size } from "../../executor/image-layout.js";
import { attempt, wpsApp, type WpsObject } from "../api.js";
import { addressOf, collection, rangeOf, sheetOf, workbook, worksheets } from "./model.js";
import { hasShape } from "./shapes.js";

/*
 * These three tools move a file between the bridge and WPS. The bridge and WPS run on the same machine, and a pane that says it
 * `readsLocalFiles` is handed a path instead of base64 (see bridge/src/office-runtime.ts, `handOverFiles`): a picture and a workbook
 * arrive as files, and a picture of a range leaves as one.
 */

/** Without a size, a picture is at most this big, so a photo does not cover the whole sheet. */
const DEFAULT_LIMIT: Size = { width: 480, height: 360 };

const FROM_PATH = "the file did not reach the task pane; this WPS pane needs the bridge to hand it files";

/** `insert_image`: a floating picture on a sheet, from the file the bridge wrote. */
export async function insertImage(input: ResolvedInsertImageInput & { imagePath?: string }): Promise<unknown> {
  if (!input.imagePath) throw new ToolFailure("invalid_arguments", `the picture's ${FROM_PATH}`);
  const sheet = sheetOf(input.sheet);
  const name = input.name ?? `Image_${Math.random().toString(36).slice(2, 7)}`;
  if (hasShape(sheet, name)) throw new ToolFailure("invalid_arguments", `a shape named '${name}' already exists; pick another name`);

  // Where it goes: a range to fill, explicit points, or the selected cell.
  const anchor = input.anchor ? rangeOf(sheet, input.anchor) : null;
  const selection = !anchor && input.left === undefined && input.top === undefined && !input.sheet ? attempt<WpsObject>(() => wpsApp().Selection, null) : null;

  // -1 keeps the picture's own size, which is the best measure of it.
  const picture = collection(sheet, "Shapes").AddPicture(input.imagePath, false, true, 0, 0, -1, -1);
  picture.Name = name;
  const own: Size = Number(picture.Width) > 0 && Number(picture.Height) > 0 ? { width: Number(picture.Width), height: Number(picture.Height) } : naturalSize(input) ?? { width: 0, height: 0 };
  const box: Box = anchor
    ? centreIn(boxOf(anchor), fitImage(own, { width: Number(anchor.Width), height: Number(anchor.Height) }))
    : { ...fitImage(own, { width: input.width, height: input.height }, DEFAULT_LIMIT), left: input.left ?? Number(selection?.Left ?? 0), top: input.top ?? Number(selection?.Top ?? 0) };
  picture.LockAspectRatio = false;
  picture.Left = box.left;
  picture.Top = box.top;
  picture.Width = box.width;
  picture.Height = box.height;
  picture.LockAspectRatio = true;

  let note: string | undefined;
  if (input.alt_text) {
    try { picture.AlternativeText = input.alt_text; } catch { note = "The picture was inserted, but this WPS cannot set alt text."; }
  }
  return {
    summary: `Inserted picture "${name}" on ${String(sheet.Name)} (${input.sourceLabel})`,
    sheet: String(sheet.Name), name, left: box.left, top: box.top, width: box.width, height: box.height, source: input.sourceLabel,
    ...(note ? { note } : {}),
  };
}

const boxOf = (range: WpsObject): Box => ({ left: Number(range.Left), top: Number(range.Top), width: Number(range.Width), height: Number(range.Height) });

/** `copy` with only a Before or only an After: WPS takes the other argument as absent. */
function copySheet(sheet: WpsObject, place: { before: WpsObject } | { after: WpsObject }): void {
  if ("before" in place) { sheet.Copy(place.before); return; }
  try { sheet.Copy(undefined, place.after); } catch { sheet.Copy(null, place.after); }
}

/** `insert_sheets_from_file`: copy sheets from a closed workbook into this one, formatting and objects with them. */
export async function insertSheetsFromFile(input: InsertSheetsFromFileInput & { filePath?: string }): Promise<unknown> {
  if (!input.filePath) throw new ToolFailure("invalid_arguments", `the workbook's ${FROM_PATH}`);
  if (input.position === "after" && !input.afterSheet) throw new ToolFailure("invalid_arguments", "position `after` needs afterSheet");
  const target = workbook();
  const names = () => worksheets().map((sheet) => String(sheet.Name));
  const before = names();
  if (input.afterSheet && !before.includes(input.afterSheet)) throw new ToolFailure("sheet_not_found", `sheet '${input.afterSheet}' not found in the open workbook`, { available: before });

  const app = wpsApp();
  const activeSheet = app.ActiveSheet;
  const source = app.Workbooks.Open(input.filePath, 0, true);
  const inserted: string[] = [];
  try {
    const available = Array.from({ length: Number(source.Worksheets.Count) }, (_, i) => String(source.Worksheets.Item(i + 1).Name));
    const wanted = input.sheets ?? available;
    let known = new Set(before);
    let anchor: string | undefined = input.position === "after" ? input.afterSheet : input.position === "end" ? before[before.length - 1] : undefined;
    for (const name of wanted) {
      const sheet = source.Worksheets.Item(name);
      // The first sheet of a file placed at the beginning goes before the open workbook's first sheet; every other goes after the one before it.
      copySheet(sheet, anchor === undefined ? { before: target.Worksheets.Item(1) } : { after: target.Worksheets.Item(anchor) });
      const added = names().filter((sheetName) => !known.has(sheetName));
      inserted.push(...added);
      known = new Set([...known, ...added]);
      anchor = added[added.length - 1] ?? anchor;
    }
  } catch (error) {
    if (inserted.length === 0) throw error;
    throw new ToolFailure("office_error", `inserted ${inserted.length} sheets, then one failed: ${error instanceof Error ? error.message : String(error)}`, { inserted });
  } finally {
    attempt(() => source.Close(false), undefined);
    attempt(() => { target.Activate(); activeSheet.Activate(); }, undefined);
  }
  return { inserted, count: inserted.length };
}

/** `read_range_image`: a picture of a range. WPS copies it as a picture, pastes it into a chart and exports the chart, which the bridge reads. */
export async function readRangeImage(input: ReadRangeImageInput & { exportPath?: string }): Promise<unknown> {
  if (!input.exportPath) throw new ToolFailure("unsupported", "this WPS pane cannot render a range without the bridge handing it a file to write");
  const sheet = sheetOf(input.sheet);
  const range = rangeOf(sheet, input.address);
  const app = wpsApp();
  const selection = attempt<WpsObject>(() => app.Selection, null);
  let holder: WpsObject = null;
  try {
    // The picture is taken first: a chart added before it would lie over the range (it is white, at the sheet's corner) and be copied in its place.
    range.CopyPicture(1, 2); // as shown on screen, as a bitmap
    holder = collection(sheet, "ChartObjects").Add(0, 0, Math.max(1, Number(range.Width)), Math.max(1, Number(range.Height)));
    attempt(() => holder.Activate(), undefined);
    holder.Chart.Paste();
    holder.Chart.Export(input.exportPath, "PNG");
  } catch (error) {
    throw new ToolFailure("office_error", `WPS could not render ${input.address} as a picture: ${error instanceof Error ? error.message : String(error)}`);
  } finally {
    app.CutCopyMode = false;
    attempt(() => holder?.Delete(), undefined);
    attempt(() => selection?.Select(), undefined);
  }
  return { sheet: String(sheet.Name), address: addressOf(range), image: { mimeType: "image/png", path: input.exportPath } };
}
