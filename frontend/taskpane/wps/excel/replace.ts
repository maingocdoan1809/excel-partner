import { type FindReplaceInput } from "../../../../protocol/src/index.js";
import { cellAddress } from "../../executor/audit.js";
import { isErrorValue } from "../../executor/common.js";
import { ReplacePlan, needsTextPrefix } from "../../executor/replace.js";
import { scanCells, sheetOf, withoutRecalculation } from "./model.js";

export async function findReplace(input: FindReplaceInput): Promise<unknown> {
  const plan = new ReplacePlan(input);
  // Error text is never replaced, so the values are read without looking for it.
  const { scanTruncated } = scanCells(input, { formulas: true }, (chunk) => {
    for (let r = 0; r < chunk.rows; r++) {
      for (let c = 0; c < chunk.columns; c++) {
        plan.visit(chunk.sheet, cellAddress(chunk.rowIndex + r, chunk.columnIndex + c), chunk.formulas[r]?.[c], chunk.values[r]?.[c]);
      }
    }
  });

  if (!input.apply) return plan.preview(scanTruncated);
  plan.assertApplicable(scanTruncated);

  const edited: Array<{ sheet: string; address: string }> = [];
  // Up to a couple of thousand single-cell edits: calculation waits until they are all in.
  withoutRecalculation(() => {
    for (const [name, list] of plan.bySheet()) {
      const sheet = sheetOf({ name });
      for (const change of list) {
        const cell = sheet.Range(change.address);
        if (change.isFormula) {
          cell.Formula = change.after;
          if (edited.length < 200) edited.push({ sheet: name, address: change.address });
        } else {
          // A replaced text that starts with "=" must stay text, not turn into a formula.
          cell.Value2 = needsTextPrefix(change.after) ? `'${change.after}` : change.after;
        }
      }
    }
  });
  const errors = edited
    .map(({ sheet, address }) => ({ sheet, address, cell: sheetOf({ name: sheet }).Range(address) }))
    .filter(({ cell }) => isErrorValue(String(cell.Text)))
    .map(({ sheet, address, cell }) => `${sheet}!${address}=${String(cell.Text)}`);
  return plan.applied(errors);
}
