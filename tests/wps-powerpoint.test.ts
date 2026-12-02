import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { TOOL_HOSTS, isKnownToolName } from "../protocol/src/index.js";
import { hostAdapterFor } from "../frontend/taskpane/host/index.js";
import { runtimeFor } from "../frontend/taskpane/host/runtime.js";
import { wpsPowerPointHost } from "../frontend/taskpane/wps/powerpoint/host.js";
import { installFakePresentation, uninstallFakePresentation, type FakePresentationApplication, type FakeSlide } from "./support/fake-wps-presentation.js";

let app: FakePresentationApplication;
let first: FakeSlide;
let second: FakeSlide;
let third: FakeSlide;
beforeEach(() => {
  app = installFakePresentation();
  first = app.addSlide(0, [{ name: "Title 1", placeholder: 3, text: "Quarterly review" }, { name: "Subtitle 2", placeholder: 4, text: "Q3" }], "Welcome everyone.\rStart on time.");
  second = app.addSlide(1, [
    { name: "Title 1", placeholder: 1, text: "Results" },
    { name: "Content 2", placeholder: 2, text: "Sales up\rCosts flat" },
    { name: "Table 3", table: [["Region", "Sales"], ["North", "10"]] },
    { name: "Logo", type: 13 },
  ], null);
  third = app.addSlide(1, [{ name: "Title 1", placeholder: 1, text: "Next steps" }]);
});
afterEach(() => uninstallFakePresentation());

const run = (tool: string, args: unknown) => wpsPowerPointHost.execute(tool, args);
const data = (tool: string, args: unknown) => run(tool, args).then((r) => { if (!r.ok) throw new Error(JSON.stringify(r.error)); return r.data as Record<string, any>; });
const failure = (tool: string, args: unknown) => run(tool, args).then((r) => { if (r.ok) throw new Error("expected a failure"); return r.error; });
const ids = () => app.ActivePresentation.slides.map((s) => String(s.SlideID));

describe("WPS Presentation", () => {
  it("is the PowerPoint host of the WPS runtime", () => {
    expect(runtimeFor("wps").detectHost()).toBe("powerpoint");
    expect(hostAdapterFor("powerpoint", "wps")).toBe(wpsPowerPointHost);
    expect(runtimeFor("wps").documentUrl()).toBe("C:\\fake.pptx");
  });

  it("offers only tools of the PowerPoint catalog, and reports every write tool as a tool it has", () => {
    for (const tool of wpsPowerPointHost.tools!) {
      expect(isKnownToolName(tool), tool).toBe(true);
      expect(TOOL_HOSTS[tool], tool).toContain("powerpoint");
    }
    for (const tool of wpsPowerPointHost.writeTools) expect(wpsPowerPointHost.tools).toContain(tool);
  });
});

describe("reading", () => {
  it("describes the deck: slides with titles and layouts, masters, size", async () => {
    const result = await data("get_presentation_metadata", {});
    expect(result).toMatchObject({ name: "fake.pptx", slide_count: 3, slide_size: { width: 960, height: 540, unit: "pt" }, masters: [{ id: "1", name: "Office Theme", layouts: 2 }] });
    expect(result.slides).toEqual([
      { id: "256", position: 1, title: "Quarterly review", layout: "Title Slide" },
      { id: "257", position: 2, title: "Results", layout: "Title and Content" },
      { id: "258", position: 3, title: "Next steps", layout: "Title and Content" },
    ]);
  });

  it("lists layouts with their placeholders", async () => {
    const result = await data("list_layouts", {});
    expect(result.masters[0].layouts).toEqual([
      { id: "1.1", name: "Title Slide", placeholders: ["Title 1", "Subtitle 2"] },
      { id: "1.2", name: "Title and Content", placeholders: ["Title 1", "Content 2"] },
    ]);
  });

  it("lists the shapes of a slide, with refs, types, text and table sizes", async () => {
    const result = await data("list_slide_shapes", { slide_id: "257" });
    expect(result.position).toBe(2);
    expect(result.shapes.map((s: any) => [s.ref, s.type, s.placeholder, s.text, s.table])).toEqual([
      ["257:2", "Placeholder", "Title", "Results", undefined],
      ["257:3", "Placeholder", "Body", "Sales up\nCosts flat", undefined],
      ["257:4", "Table", undefined, undefined, { rows: 2, columns: 2 }],
      ["257:5", "Image", undefined, undefined, undefined],
    ]);
  });

  it("lists the slide in view when no slide is named", async () => {
    app.viewSlide = third;
    expect((await data("list_slide_shapes", {})).slide_id).toBe("258");
  });

  it("reads the text of one shape, of a table, and of a whole slide", async () => {
    expect((await data("read_slide_text", { ref: "257:3" })).shapes).toMatchObject([{ ref: "257:3", text: "Sales up\nCosts flat" }]);
    const slide = await data("read_slide_text", { slide_id: "257" });
    expect(slide.title_shape).toBe("257:2");
    expect(slide.shapes.map((s: any) => s.ref)).toEqual(["257:2", "257:3", "257:4"]);
    expect(slide.shapes[2].table).toEqual([["Region", "Sales"], ["North", "10"]]);
  });

  it("refuses a shape without text, and a shape or slide that does not exist", async () => {
    expect((await failure("read_slide_text", { ref: "257:5" })).message).toContain("no text");
    expect((await failure("read_slide_text", { ref: "257:99" })).message).toContain("does not exist");
    expect((await failure("read_slide_text", { slide_id: "999" })).message).toContain("does not exist");
  });

  it("reads the speaker notes of every slide, empty for a slide without a notes page", async () => {
    const result = await data("read_slide_notes", {});
    expect(result.slides).toEqual([
      { slide_id: "256", position: 1, notes: "Welcome everyone.\nStart on time.", has_notes_page: true },
      { slide_id: "257", position: 2, notes: "", has_notes_page: false },
      { slide_id: "258", position: 3, notes: "", has_notes_page: false },
    ]);
  });

  it("reports what is selected: the slide in view, a slide range, a shape", async () => {
    app.viewSlide = second;
    expect(await data("get_selection", {})).toMatchObject({ host: "powerpoint", slides: [{ id: "257", position: 2, title: "Results" }], shapes: [] });
    expect((await wpsPowerPointHost.readSelectionLabel()).label).toBe("Slide 2");
    app.selection = { Type: 2, shapes: [second.shapes[1]!] };
    const shape = await data("get_selection", {});
    expect(shape.shapes).toEqual([{ ref: "257:3", id: "3", name: "Content 2", type: "Placeholder" }]);
    expect((await wpsPowerPointHost.readSelectionLabel()).label).toBe("Content 2 (slide 2)");
  });
});

describe("edit_slide_text", () => {
  it("replaces the text of a shape, a line break becoming a paragraph", async () => {
    const result = await data("edit_slide_text", { ref: "257:3", text: "A\nB" });
    expect(second.shapes[1]!.text).toBe("A\rB");
    expect(result).toMatchObject({ edited: 1, failed: 0, results: [{ ref: "257:3", ok: true, name: "Content 2", before: "Sales up\nCosts flat" }] });
  });

  it("edits several shapes, reporting the ones it could not", async () => {
    const result = await data("edit_slide_text", { edits: [{ ref: "256:2", text: "New title" }, { ref: "257:4", text: "x" }, { ref: "257:99", text: "y" }] });
    expect(first.shapes[0]!.text).toBe("New title");
    expect(result).toMatchObject({ edited: 1, failed: 2 });
    expect(result.results[1].error).toContain("table");
    expect(result.results[2].error).toContain("does not exist");
  });

  it("fails when nothing could be edited", async () => {
    expect((await failure("edit_slide_text", { ref: "257:5", text: "x" })).message).toContain("no text frame");
  });
});

describe("notes", () => {
  it("writes the notes of a slide, and clears them", async () => {
    const result = await data("set_slide_notes", { slide_id: "256", text: "One\nTwo" });
    expect(first.notes).toBe("One\rTwo");
    expect(result).toMatchObject({ slide_id: "256", position: 1 });
    await data("set_slide_notes", { slide_id: "256", text: "" });
    expect(first.notes).toBe("");
  });

  it("says when the slide has no notes page", async () => {
    expect((await failure("set_slide_notes", { slide_id: "257", text: "x" })).message).toContain("no notes page");
  });
});

describe("slides", () => {
  it("adds a slide with a layout, at a position, and lists its placeholders", async () => {
    const result = await data("add_slide", { layout_id: "1.2", position: 2 });
    expect(result).toMatchObject({ position: 2, slide_count: 4, layout: "Title and Content" });
    expect(result.shapes.map((s: any) => s.name)).toEqual(["Title 1", "Content 2"]);
    expect(ids()).toEqual(["256", String(result.slide_id), "257", "258"]);
  });

  it("adds at the end by default, and says which layouts exist for a wrong one", async () => {
    await data("modify_presentation_structure", { operation: "add", layout_id: "1.1" });
    expect(app.ActivePresentation.slides.at(-1)!.layout.Name).toBe("Title Slide");
    const error = await failure("add_slide", { layout_id: "9.9" });
    expect(error.message).toContain("list_layouts");
  });

  it("duplicates a slide next to the original, or at a position", async () => {
    const copy = await data("duplicate_slide", { slide_id: "256" });
    expect(copy).toMatchObject({ position: 2, slide_count: 4, shape_count: 2 });
    const far = await data("duplicate_slide", { slide_id: "256", position: 4 });
    expect(far.position).toBe(4);
  });

  it("moves a slide, clamping a position past the end", async () => {
    expect(await data("move_slide", { slide_id: "256", position: 3 })).toMatchObject({ from: 1, position: 3 });
    expect(ids()).toEqual(["257", "258", "256"]);
    expect((await data("move_slide", { slide_id: "257", position: 99 })).note).toContain("past the last slide");
    expect(ids()).toEqual(["258", "256", "257"]);
  });

  it("deletes slides only when told the person agreed, and never all of them", async () => {
    expect((await failure("modify_presentation_structure", { operation: "delete", slide_id: "257" })).code).toBe("confirmation_required");
    expect(ids()).toHaveLength(3);
    await data("modify_presentation_structure", { operation: "delete", slide_ids: ["257", "258"], confirm_delete: true });
    expect(ids()).toEqual(["256"]);
    expect((await failure("modify_presentation_structure", { operation: "delete", slide_id: "256", confirm_delete: true })).message).toContain("every slide");
  });
});

describe("a tool WPS Presentation does not have", () => {
  it("is refused by name", async () => {
    expect((await failure("read_connected_file", {})).code).toBe("unknown_tool");
  });
});
