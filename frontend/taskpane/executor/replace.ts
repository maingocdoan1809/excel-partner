import { MAX_REPLACE_CELLS, type FindReplaceInput } from "../../../protocol/src/index.js";
import { cellAddress, scanCells } from "./audit.js";
import { ToolFailure, isErrorValue, runExcel } from "./common.js";

export interface Change {
  sheet: string;
  address: string;
  before: string;
  after: string;
  isFormula: boolean;
}

export const escapeRegExp = (text: string) => text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

/** Text Excel would otherwise turn into a formula, number or date when written back as a value. */
export function needsTextPrefix(text: string): boolean {
  if (text.startsWith("=")) return true;
  const trimmed = text.trim();
  if (trimmed === "") return false;
  return !Number.isNaN(Number(trimmed)) || /^\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}$/.test(trimmed);
}

/** What a find-and-replace call collects while the cells are scanned; the scan itself is each host's. */
export class ReplacePlan {
  readonly changes: Change[] = [];
  total = 0;
  private readonly pattern: RegExp;

  constructor(private readonly input: FindReplaceInput) {
    const source = escapeRegExp(input.find);
    this.pattern = new RegExp(input.wholeCell ? `^${source}$` : source, input.matchCase ? "g" : "gi");
  }

  /** Look at one cell: its formula text (`raw`) and its value. */
  visit(sheet: string, address: string, raw: unknown, value: unknown): void {
    const text = String(raw ?? "");
    const isFormula = text.startsWith("=");
    let before: string;
    if (isFormula) {
      if (!this.input.inFormulas) return;
      before = text;
    } else {
      if (typeof value !== "string" || isErrorValue(value)) return;
      before = value;
    }
    this.pattern.lastIndex = 0;
    if (!this.pattern.test(before)) return;
    this.pattern.lastIndex = 0;
    const after = before.replace(this.pattern, () => this.input.replace);
    if (after === before) return;
    this.total++;
    if (this.changes.length <= MAX_REPLACE_CELLS) this.changes.push({ sheet, address, before, after, isFormula });
  }

  /** The answer of a call that only previews. */
  preview(scanTruncated: boolean) {
    const { total, changes, input } = this;
    return {
      applied: false,
      totalMatches: total,
      returned: Math.min(total, input.limit, changes.length),
      hasMore: total > input.limit,
      changes: changes.slice(0, input.limit).map(({ sheet, address, before, after }) => ({ sheet, address, before, after })),
      scanTruncated,
      message:
        total === 0
          ? "Nothing to replace."
          : `Preview only; nothing was changed. Call again with apply=true to replace in ${total} cell(s).${total > MAX_REPLACE_CELLS ? ` That is more than the ${MAX_REPLACE_CELLS}-cell limit per call: narrow the range first.` : ""}`,
    };
  }

  /** Refuse an apply that would change too much, or from a scan that did not see everything. */
  assertApplicable(scanTruncated: boolean): void {
    if (this.total > MAX_REPLACE_CELLS) {
      throw new ToolFailure("size_limit_exceeded", `${this.total} cells would change (limit ${MAX_REPLACE_CELLS} per call). Narrow the range with sheet/address and retry.`);
    }
    if (scanTruncated) throw new ToolFailure("size_limit_exceeded", "The workbook is too large to scan in one call. Narrow the range with sheet/address and retry.");
  }

  /** The changes by sheet, for writing them. */
  bySheet(): Map<string, Change[]> {
    const grouped = new Map<string, Change[]>();
    for (const change of this.changes) grouped.set(change.sheet, [...(grouped.get(change.sheet) ?? []), change]);
    return grouped;
  }

  /** The answer of a call that made the changes; `errors` lists the edited formulas that now evaluate to an error. */
  applied(errors: string[]) {
    return {
      applied: true,
      replaced: this.changes.length,
      sheets: [...this.bySheet().keys()],
      changes: this.changes.slice(0, 20).map(({ sheet, address, before, after }) => ({ sheet, address, before, after })),
      ...(errors.length > 0 ? { messages: [`${errors.length} edited formula(s) now evaluate to an error: ${errors.slice(0, 5).join(", ")}. Fix or revert them.`] } : {}),
    };
  }
}

export async function findReplace(input: FindReplaceInput): Promise<unknown> {
  return runExcel(async (context) => {
    const plan = new ReplacePlan(input);
    const { scanTruncated } = await scanCells(context, input, (chunk) => {
      for (let r = 0; r < chunk.rows; r++) {
        for (let c = 0; c < chunk.columns; c++) {
          plan.visit(chunk.sheet, cellAddress(chunk.rowIndex + r, chunk.columnIndex + c), chunk.formulas[r]?.[c], chunk.values[r]?.[c]);
        }
      }
    });

    if (!input.apply) return plan.preview(scanTruncated);
    plan.assertApplicable(scanTruncated);
    const bySheet = plan.bySheet();

    const formulaCells: Array<{ sheet: string; address: string; range: Excel.Range }> = [];
    for (const [name, list] of bySheet) {
      const sheet = context.workbook.worksheets.getItem(name);
      for (const change of list) {
        const range = sheet.getRange(change.address);
        if (change.isFormula) {
          range.formulas = [[change.after]];
          if (formulaCells.length < 200) formulaCells.push({ sheet: name, address: change.address, range });
        } else {
          // A replaced text that starts with "=" must stay text, not turn into a formula.
          range.values = [[needsTextPrefix(change.after) ? `'${change.after}` : change.after]];
        }
      }
    }
    formulaCells.forEach((cell) => cell.range.load("values"));
    await context.sync();

    const errors = formulaCells
      .filter((cell) => isErrorValue(cell.range.values[0]?.[0]))
      .map((cell) => `${cell.sheet}!${cell.address}=${cell.range.values[0]![0]}`);

    return plan.applied(errors);
  });
}
