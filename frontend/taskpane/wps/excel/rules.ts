import type { CfFormat, CfRule, ConditionalFormatInput, DataValidationInput, ValidationRule } from "../../../../protocol/src/index.js";
import { ToolFailure } from "../../executor/common.js";
import { ruleFormula } from "../../executor/rules.js";
import { attempt, wpsApp, type WpsObject } from "../api.js";
import { addressOf, rangeOf, sheetOf, toColor } from "./model.js";

/** VBA's `XlFormatConditionOperator` / `XlFormatConditionType`, which WPS shares and does not export. */
const CF_OPERATOR = { between: 1, notBetween: 2, equalTo: 3, notEqualTo: 4, greaterThan: 5, lessThan: 6, greaterThanOrEqual: 7, lessThanOrEqual: 8 } as const;
const CF_TYPE = { cellValue: 1, expression: 2, topBottom: 5, uniqueValues: 8 } as const;
const CF_TYPE_NAME: Record<number, string> = { 1: "CellValue", 2: "Custom", 3: "ColorScale", 4: "DataBar", 5: "TopBottom", 6: "IconSet", 8: "PresetCriteria", 9: "ContainsText" };
/** Excel's icon set constants (`xlIconSet`). */
const ICON_SET = {
  threeArrows: 1, threeArrowsGray: 2, threeFlags: 3, threeTrafficLights1: 4, threeTrafficLights2: 5, threeSigns: 6, threeSymbols: 7,
  fourArrows: 9, fourTrafficLights: 13, fiveArrows: 14, fiveRating: 16, threeTriangles: 19,
} as const;
const COLOR_CRITERION = { lowest: 1, highest: 2, percentile: 5 } as const;

function paint(condition: WpsObject, format: CfFormat): void {
  if (format.fillColor) condition.Interior.Color = toColor(format.fillColor);
  if (format.fontColor) condition.Font.Color = toColor(format.fontColor);
  if (format.bold !== undefined) condition.Font.Bold = format.bold;
  if (format.italic !== undefined) condition.Font.Italic = format.italic;
  if (format.strikethrough !== undefined) condition.Font.Strikethrough = format.strikethrough;
}

/**
 * A formula rule is relative to the cell that is selected when it is added (VBA, unlike Office.js, has no "top-left of the range"),
 * so the first cell of the range is selected while the rule goes in, and the person's selection is put back.
 */
function fromTopLeft<T>(sheet: WpsObject, range: WpsObject, work: () => T): T {
  const app = wpsApp();
  const activeSheet = app.ActiveSheet;
  const selection = attempt(() => app.Selection, null);
  sheet.Activate();
  attempt(() => range.Cells.Item(1, 1).Select(), undefined);
  try { return work(); } finally {
    activeSheet.Activate();
    attempt(() => selection?.Select(), undefined);
  }
}

const quote = (text: string): string => `"${text.replace(/"/g, '""')}"`;

function textFormula(rule: Extract<CfRule, { type: "containsText" }>, topLeft: string): string {
  const text = quote(rule.text);
  switch (rule.match) {
    case "contains": return `=ISNUMBER(SEARCH(${text},${topLeft}))`;
    case "notContains": return `=ISERROR(SEARCH(${text},${topLeft}))`;
    case "beginsWith": return `=LEFT(${topLeft},${rule.text.length})=${text}`;
    case "endsWith": return `=RIGHT(${topLeft},${rule.text.length})=${text}`;
  }
}

function addRule(sheet: WpsObject, range: WpsObject, rule: CfRule): void {
  const conditions = range.FormatConditions;
  switch (rule.type) {
    case "cellValue": {
      const condition = rule.value2 !== undefined
        ? conditions.Add(CF_TYPE.cellValue, CF_OPERATOR[rule.operator], ruleFormula(rule.value), ruleFormula(rule.value2))
        : conditions.Add(CF_TYPE.cellValue, CF_OPERATOR[rule.operator], ruleFormula(rule.value));
      paint(condition, rule.format);
      return;
    }
    case "containsText": {
      const topLeft = String(range.Cells.Item(1, 1).Address(false, false));
      fromTopLeft(sheet, range, () => paint(conditions.Add(CF_TYPE.expression, CF_OPERATOR.between, textFormula(rule, topLeft)), rule.format));
      return;
    }
    case "custom": {
      const formula = rule.formula.startsWith("=") ? rule.formula : `=${rule.formula}`;
      fromTopLeft(sheet, range, () => paint(conditions.Add(CF_TYPE.expression, CF_OPERATOR.between, formula), rule.format));
      return;
    }
    case "colorScale": {
      const scale = conditions.AddColorScale(rule.midColor ? 3 : 2);
      const criteria = scale.ColorScaleCriteria;
      const last = rule.midColor ? 3 : 2;
      criteria.Item(1).Type = COLOR_CRITERION.lowest;
      criteria.Item(1).FormatColor.Color = toColor(rule.minColor);
      if (rule.midColor) {
        criteria.Item(2).Type = COLOR_CRITERION.percentile;
        criteria.Item(2).Value = 50;
        criteria.Item(2).FormatColor.Color = toColor(rule.midColor);
      }
      criteria.Item(last).Type = COLOR_CRITERION.highest;
      criteria.Item(last).FormatColor.Color = toColor(rule.maxColor);
      return;
    }
    case "dataBar": {
      const bar = conditions.AddDatabar();
      if (rule.color) bar.BarColor.Color = toColor(rule.color);
      if (rule.negativeColor) attempt(() => { bar.NegativeBarFormat.ColorType = 0; bar.NegativeBarFormat.Color.Color = toColor(rule.negativeColor!); }, undefined);
      attempt(() => { bar.BarFillType = 0; }, undefined);
      bar.ShowValue = rule.showValue;
      return;
    }
    case "iconSet": {
      const icons = conditions.AddIconSetCondition();
      icons.IconSet = wpsApp().ActiveWorkbook.IconSets.Item(ICON_SET[rule.style]);
      icons.ReverseOrder = rule.reverse;
      icons.ShowIconOnly = !rule.showValue;
      return;
    }
    case "topBottom": {
      const condition = conditions.AddTop10();
      condition.TopBottom = rule.kind.startsWith("top") ? 1 : 2;
      condition.Rank = rule.rank;
      condition.Percent = rule.kind.endsWith("Percent");
      paint(condition, rule.format);
      return;
    }
    case "duplicates": {
      const condition = conditions.AddUniqueValues();
      condition.DupeUnique = rule.unique ? 0 : 1;
      paint(condition, rule.format);
      return;
    }
  }
}

export async function conditionalFormat(input: ConditionalFormatInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const range = input.address ? rangeOf(sheet, input.address) : sheet.Cells;
  const where = input.address ? addressOf(range) : "entire sheet";

  if (input.operation === "add") {
    addRule(sheet, range, input.rule!);
    return { sheet: String(sheet.Name), address: where, added: input.rule!.type };
  }
  if (input.operation === "clear") {
    range.FormatConditions.Delete();
    return { sheet: String(sheet.Name), address: where, cleared: true };
  }
  const conditions = range.FormatConditions;
  const rules: Array<{ type: string; priority: number; address: string }> = [];
  for (let i = 1; i <= conditions.Count; i++) {
    const condition = conditions.Item(i);
    rules.push({
      type: CF_TYPE_NAME[Number(condition.Type)] ?? String(condition.Type),
      priority: Number(condition.Priority),
      address: attempt(() => String(condition.AppliesTo.Address(false, false)), where),
    });
  }
  return { sheet: String(sheet.Name), rules };
}

/* -------------------------------------------------------------------------- */
/* Data validation                                                             */
/* -------------------------------------------------------------------------- */

/** VBA's `XlDVType`, `XlFormatConditionOperator` and `XlDVAlertStyle`. */
const DV_TYPE = { whole: 1, decimal: 2, list: 3, date: 4, time: 5, textLength: 6, custom: 7 } as const;
const DV_TYPE_NAME: Record<number, string> = { 0: "Input", 1: "WholeNumber", 2: "Decimal", 3: "List", 4: "Date", 5: "Time", 6: "TextLength", 7: "Custom" };
const ALERT_STYLE = { stop: 1, warning: 2, information: 3 } as const;

/** A bound as the formula text VBA takes: an ISO date or time becomes a DATE()/TIME() call, a number or formula goes through. */
function bound(value: string | number): string {
  if (typeof value === "number") return String(value);
  const date = /^(\d{4})-(\d{2})-(\d{2})$/.exec(value);
  if (date) return `=DATE(${Number(date[1])},${Number(date[2])},${Number(date[3])})`;
  const time = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(value);
  if (time) return `=TIME(${Number(time[1])},${Number(time[2])},${Number(time[3] ?? 0)})`;
  return value;
}

/** The alert style is an argument of `Add`: WPS will not let it be changed on a rule that exists ("Cannot redefine property: AlertStyle"). */
function addValidation(validation: WpsObject, rule: ValidationRule, alert: number): void {
  if (rule.type === "list") {
    if (Array.isArray(rule.source) && rule.source.some((item) => item.includes(","))) {
      throw new ToolFailure("invalid_arguments", "list items cannot contain commas; use a range source instead");
    }
    validation.Add(DV_TYPE.list, alert, 1, Array.isArray(rule.source) ? rule.source.join(",") : rule.source);
    validation.InCellDropdown = rule.inCellDropDown;
    return;
  }
  if (rule.type === "custom") { validation.Add(DV_TYPE.custom, alert, 1, rule.formula); return; }
  const operator = CF_OPERATOR[rule.operator];
  if (rule.value2 !== undefined) validation.Add(DV_TYPE[rule.type], alert, operator, bound(rule.value1), bound(rule.value2));
  else validation.Add(DV_TYPE[rule.type], alert, operator, bound(rule.value1));
}

export async function dataValidation(input: DataValidationInput): Promise<unknown> {
  const sheet = sheetOf(input.sheet);
  const range = rangeOf(sheet, input.address);
  const validation = range.Validation;
  const where = addressOf(range);

  if (input.operation === "clear") {
    validation.Delete();
    return { sheet: String(sheet.Name), address: where, cleared: true };
  }
  if (input.operation === "get") {
    const type = attempt(() => (validation.Type === undefined || validation.Type === null ? null : Number(validation.Type)), null);
    if (type === null || Number.isNaN(type)) return { sheet: String(sheet.Name), address: where, type: "None" };
    return {
      sheet: String(sheet.Name), address: where, type: DV_TYPE_NAME[type] ?? String(type),
      rule: { formula1: attempt(() => String(validation.Formula1), null), formula2: attempt(() => String(validation.Formula2), null), operator: attempt(() => Number(validation.Operator), null) },
      ignoreBlanks: attempt(() => Boolean(validation.IgnoreBlank), null),
      prompt: { showPrompt: attempt(() => Boolean(validation.ShowInput), false), title: attempt(() => String(validation.InputTitle), ""), message: attempt(() => String(validation.InputMessage), "") },
      errorAlert: { showAlert: attempt(() => Boolean(validation.ShowError), false), style: attempt(() => Number(validation.AlertStyle), null), title: attempt(() => String(validation.ErrorTitle), ""), message: attempt(() => String(validation.ErrorMessage), "") },
    };
  }

  validation.Delete(); // Add refuses a range that already has a rule
  addValidation(validation, input.rule!, ALERT_STYLE[input.errorAlert?.style ?? "stop"]);
  validation.IgnoreBlank = input.ignoreBlanks;
  if (input.prompt) {
    validation.ShowInput = true;
    validation.InputTitle = input.prompt.title ?? "";
    validation.InputMessage = input.prompt.message;
  }
  if (input.errorAlert) {
    validation.ShowError = true;
    validation.ErrorTitle = input.errorAlert.title ?? "";
    validation.ErrorMessage = input.errorAlert.message;
  }
  return { sheet: String(sheet.Name), address: where, type: input.rule!.type };
}
