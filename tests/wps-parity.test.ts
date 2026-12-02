import { afterEach, describe, expect, it } from "vitest";
import { z } from "zod";
import { SERVER_TOOLS, TOOL_HOSTS, toolGroupsFromEnv, type HostId } from "../protocol/src/index.js";
import { officeToolCatalog } from "../shared/src/catalog.js";
import { hostAdapterFor } from "../frontend/taskpane/host/index.js";
import { wpsToolRunner } from "../frontend/taskpane/wps/tool-runner.js";
import { findOccurrence, locateMatch } from "../frontend/taskpane/wps/word/anchor.js";
import { AUTO_SHAPE, autoShapeCode, autoShapeName } from "../frontend/taskpane/wps/autoshape.js";
import { fromColor, toColor } from "../frontend/taskpane/wps/color.js";
import { installFakeWriter, uninstallFakeWriter } from "./support/fake-wps-writer.js";

afterEach(() => uninstallFakeWriter());

describe("every tool of an Office application has an answer in WPS", () => {
  for (const host of ["excel", "word", "powerpoint"] as const satisfies readonly HostId[]) {
    it(`${host}: the pane runs it, or the bridge answers it`, () => {
      const adapter = hostAdapterFor(host, "wps");
      const tools = Object.keys(TOOL_HOSTS).filter((tool) => TOOL_HOSTS[tool]!.includes(host));
      const unanswered = tools.filter((tool) => !adapter.tools!.includes(tool) && !(SERVER_TOOLS as readonly string[]).includes(tool));
      // edit_slide_xml needs PowerPoint's one-slide export; WPS answers it by saying so and pointing to the script tool.
      expect(unanswered).toEqual([]);
    });

    it(`${host}: tells the bridge it opens files by path, and lists its write tools among its tools`, () => {
      const adapter = hostAdapterFor(host, "wps");
      expect(adapter.readsLocalFiles).toBe(true);
      for (const tool of adapter.writeTools) expect(adapter.tools).toContain(tool);
    });
  }
});

describe("the WPS script tool", () => {
  it("is described to a WPS pane with the values each application gives the code", () => {
    const wps = toolGroupsFromEnv({ EXCEL_RUNTIME: "wps" });
    const scope = { excel: "workbook", word: "document", powerpoint: "presentation" } as const;
    for (const host of ["excel", "word", "powerpoint"] as const) {
      const tool = officeToolCatalog(host, true, wps).find((candidate) => candidate.name === "execute_office_js")!;
      expect(JSON.stringify(tool.inputSchema)).toContain(scope[host]);
      expect(JSON.stringify(tool.inputSchema)).not.toContain("RequestContext");
      expect(tool.description).toContain("WPS");
    }
  });
});

describe("the arguments a WPS tool runner passes on", () => {
  it("sets the bridge's file paths aside while a strict schema parses, and puts them back", async () => {
    let seen: unknown;
    const run = wpsToolRunner({ render: (async (input: unknown) => { seen = input; return { ok: true }; }) as never }, { render: z.object({ slide_id: z.string(), width: z.number().default(960) }).strict() });
    const result = await run("render", { slide_id: "256", exportPath: "C:\\scratch\\a.png" });
    expect(result.ok).toBe(true);
    expect(seen).toEqual({ slide_id: "256", width: 960, exportPath: "C:\\scratch\\a.png" });
    expect((await run("render", { slide_id: "256", surprise: 1 })).ok).toBe(false);
  });

  it("hands the request's signal to a tool that waits for the person", async () => {
    let signal: AbortSignal | undefined;
    const run = wpsToolRunner({ wait: (async (_input: unknown, given?: AbortSignal) => { signal = given; return {}; }) as never });
    const controller = new AbortController();
    await run("wait", {}, controller.signal);
    expect(signal).toBe(controller.signal);
  });
});

describe("shapes and colours shared by the WPS applications", () => {
  it("name an auto-shape both ways, ignoring case, and refuse a name the table lacks", () => {
    expect(autoShapeCode("roundrectangle")).toBe(5);
    expect(autoShapeName(AUTO_SHAPE.FlowChartDecision!)).toBe("FlowChartDecision");
    expect(autoShapeCode("NotAShape")).toBeUndefined();
  });

  it("turn #RRGGBB into WPS's blue-green-red number and back", () => {
    expect(toColor("#FF0000")).toBe(0x0000ff);
    expect(fromColor(toColor("#1F4E79"))).toBe("#1F4E79");
  });
});

describe("text in a paragraph that holds a field", () => {
  /**
   * Writer reports a paragraph's text without its field code, but the document's character positions count the code. A stand-in with a
   * hidden code in front of the text: positions found from the reported text are off, and Find knows where the text really is.
   */
  function withHiddenCode() {
    const app = installFakeWriter(["Intro", "Visible text"]);
    const doc = app.ActiveDocument as unknown as Record<string, any>;
    const real = "Intro\rHIDDENCODE Visible text\r";
    doc.Content = { Start: 0, End: real.length };
    const original = doc.Range.bind(doc);
    doc.Range = (start: number, end: number) => {
      const range = original(start, end);
      return Object.defineProperty(range, "Text", { get: () => real.slice(start, end).replace("HIDDENCODE ", ""), configurable: true });
    };
    // Find over the real text: each Execute moves the range to the next hit.
    const makeRange = (start: number, end: number) => {
      const range: Record<string, any> = { Start: start, End: end, Find: { Text: "", MatchCase: true, Forward: true, Wrap: 0, ClearFormatting() {} } };
      range.SetRange = (s: number, e: number) => { range.Start = s; range.End = e; };
      range.Find.Execute = () => {
        const at = real.indexOf(range.Find.Text, range.Start);
        if (at === -1 || at + range.Find.Text.length > range.End) return false;
        range.Start = at; range.End = at + range.Find.Text.length;
        return true;
      };
      return range;
    };
    const content = makeRange(0, real.length);
    doc.Content = content;
    const rangeOfDoc = doc.Range;
    doc.Range = (start: number, end: number) => (start === 0 && end === real.length ? makeRange(0, real.length) : rangeOfDoc(start, end));
    return real;
  }

  it("is found by Writer's own search, one occurrence after another", () => {
    const real = withHiddenCode();
    expect(findOccurrence("text", 1, true)).toEqual({ start: real.indexOf("text"), end: real.indexOf("text") + 4 });
    expect(findOccurrence("text", 2, true)).toBeNull();
  });

  it("is located by Find when the positions from the paragraph texts hold other text", () => {
    withHiddenCode();
    const wrong = { occurrence: 1, paragraphIndex: 1, style: "Normal", start: 6, end: 10, text: "text", context: "" };
    // The positions 6..10 hold "HIDD" in the real text, so the match is looked up again.
    const range = locateMatch(wrong, true);
    expect(range.Text).toBe("text");
  });
});
