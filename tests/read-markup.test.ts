import { describe, expect, it } from "vitest";
import { toMarkup } from "../frontend/taskpane/executor/styles.js";

describe("toMarkup", () => {
  it("keeps emphasis, strike-through and colours", () => {
    const props = { format: { font: { bold: true, strikethrough: true, underline: "Single", color: "#FF0000", size: 14, name: "Arial" }, fill: { color: "#FFFF00" }, horizontalAlignment: "Center" } };
    expect(toMarkup(props)).toEqual({ bold: true, strikethrough: true, underline: "single", fontColor: "#ff0000", backgroundColor: "#ffff00" });
  });

  it("leaves default cells empty so they are not listed", () => {
    expect(toMarkup({ format: { font: { bold: false, underline: "None", color: "#000000", size: 11 }, fill: { color: "#FFFFFF" } } })).toEqual({});
  });
});
