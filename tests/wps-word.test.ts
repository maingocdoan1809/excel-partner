import { afterEach, describe, expect, it } from "vitest";
import { TOOL_HOSTS, isKnownToolName } from "../protocol/src/index.js";
import { hostAdapterFor } from "../frontend/taskpane/host/index.js";
import { runtimeFor } from "../frontend/taskpane/host/runtime.js";
import { wpsWordHost } from "../frontend/taskpane/wps/word/host.js";
import { installFakeWriter, uninstallFakeWriter, type FakeWriterApplication } from "./support/fake-wps-writer.js";

let app: FakeWriterApplication;
afterEach(() => uninstallFakeWriter());

const DOC = [
  { text: "Report", style: "Title" },
  { text: "Intro", style: "Heading 1" },
  "The cat sat. The cat left.",
  { text: "Details", style: "Heading 1" },
  { text: "Facts", style: "Heading 2" },
  "Cats purr.",
  "The end",
];
const open = (paras: Parameters<typeof installFakeWriter>[0] = DOC) => { app = installFakeWriter(paras); return app; };
const texts = () => app.ActiveDocument.paras.map((p) => p.text);
const styles = () => app.ActiveDocument.paras.map((p) => p.style);

const run = (tool: string, args: unknown) => wpsWordHost.execute(tool, args);
const data = (tool: string, args: unknown) => run(tool, args).then((r) => { if (!r.ok) throw new Error(JSON.stringify(r.error)); return r.data as Record<string, any>; });
const failure = (tool: string, args: unknown) => run(tool, args).then((r) => { if (r.ok) throw new Error("expected a failure"); return r.error; });

describe("WPS Writer", () => {
  it("is the Word host of the WPS runtime", () => {
    open();
    expect(runtimeFor("wps").detectHost()).toBe("word");
    expect(hostAdapterFor("word", "wps")).toBe(wpsWordHost);
  });

  it("offers only tools of the Word catalog, and reports every write tool as a tool it has", () => {
    for (const tool of wpsWordHost.tools!) {
      expect(isKnownToolName(tool), tool).toBe(true);
      expect(TOOL_HOSTS[tool], tool).toContain("word");
    }
    for (const tool of wpsWordHost.writeTools) expect(wpsWordHost.tools).toContain(tool);
  });

  it("names the open document", async () => {
    open();
    expect(await wpsWordHost.readName()).toBe("fake.docx");
  });
});

describe("reading", () => {
  it("lists the headings, a Title counting as level 1", async () => {
    open();
    const result = await data("get_doc_outline", {});
    expect(result.paragraphCount).toBe(7);
    expect(result.headings.map((h: any) => [h.index, h.level, h.text])).toEqual([[0, 1, "Report"], [1, 1, "Intro"], [3, 1, "Details"], [4, 2, "Facts"]]);
  });

  it("reads the section under a heading up to the next heading of its level", async () => {
    open();
    const result = await data("read_doc_section", { heading: "details" });
    expect(result.startIndex).toBe(3);
    expect(result.endIndex).toBe(6);
    expect(result.paragraphs.map((p: any) => p.text)).toEqual(["Details", "Facts", "Cats purr.", "The end"]);
    expect(result.paragraphs[0]).toMatchObject({ style: "Heading 1", heading_level: 1 });

    const first = await data("read_doc_section", { heading: "Intro", count: 1 });
    expect(first).toMatchObject({ nextIndex: 2, sectionEndIndex: 3, truncated: true });
    const last = await data("read_doc_section", { paragraph_index: first.nextIndex, end_paragraph_index: first.sectionEndIndex });
    expect(last).toMatchObject({ startIndex: 2, endIndex: 2, truncated: false });
  });

  it("says which headings exist when one is missing", async () => {
    open();
    const error = await failure("read_doc_section", { heading: "Nope" });
    expect(error.code).toBe("range_not_found");
    expect(error.message).toContain("Intro");
  });

  it("searches across the document with the occurrence numbers edit_doc_text takes", async () => {
    open();
    const result = await data("search_doc_text", { query: "cat" });
    expect(result.total).toBe(3);
    expect(result.matches.map((m: any) => [m.occurrence, m.paragraph_index])).toEqual([[1, 2], [2, 2], [3, 5]]);
    expect((await data("search_doc_text", { query: "cat", match_case: true })).total).toBe(2);
    expect((await data("search_doc_text", { query: "cat", whole_word: true })).total).toBe(2);
  });

  it("reports the selection and the cursor", async () => {
    open();
    app.select(0, 0);
    expect(await data("get_selection", {})).toMatchObject({ host: "word", cursor: true, style: "Title", paragraphs: 1, text: "", trackChanges: false });
    app.select(14, 28);
    const selected = await data("get_selection", {});
    expect(selected).toMatchObject({ cursor: false, text: "he cat sat. Th", paragraphs: 1 });
    expect((await wpsWordHost.readSelectionLabel()).label).toBe("“he cat sat. Th”");
  });
});

describe("edit_doc_text", () => {
  it("replaces the first match, and says there are others", async () => {
    open();
    const result = await data("edit_doc_text", { old_text: "The cat", new_text: "A dog" });
    expect(texts()[2]).toBe("A dog sat. The cat left.");
    expect(result).toMatchObject({ replaced: 1, matches: 2, occurrence: 1 });
    expect(result.note).toContain("occurrence");
  });

  it("replaces a chosen occurrence, and every one with all", async () => {
    open();
    await data("edit_doc_text", { old_text: "cat", new_text: "dog", occurrence: 2 });
    expect(texts()[2]).toBe("The cat sat. The dog left.");
    const result = await data("edit_doc_text", { old_text: "at", new_text: "AT", all: true });
    expect(result.replaced).toBeGreaterThan(2);
    expect(texts()[2]).toBe("The cAT sAT. The dog left.");
  });

  it("deletes with an empty replacement, and is case-sensitive unless told otherwise", async () => {
    open();
    expect((await failure("edit_doc_text", { old_text: "the end", new_text: "x" })).code).toBe("range_not_found");
    await data("edit_doc_text", { old_text: "the end", new_text: "", match_case: false });
    expect(texts()[6]).toBe("");
  });

  it("changes text that spans two paragraphs, joining them", async () => {
    open();
    await data("edit_doc_text", { old_text: "left.\nDetails", new_text: "left. Details" });
    expect(texts().slice(2, 4)).toEqual(["The cat sat. The cat left. Details", "Facts"]);
  });

  it("starts a paragraph for a line break in the new text", async () => {
    open();
    await data("edit_doc_text", { old_text: "Cats purr.", new_text: "One\nTwo" });
    expect(texts().slice(5, 8)).toEqual(["One", "Two", "The end"]);
  });

  it("leaves Track Changes on when it was asked to track", async () => {
    open();
    const result = await data("edit_doc_text", { old_text: "Intro", new_text: "Start", track: true });
    expect(result).toMatchObject({ tracked: true, track_changes_left_on: true });
    expect(app.ActiveDocument.TrackRevisions).toBe(true);
  });

  it("changes nothing when a position does not hold the text it was found as", async () => {
    open();
    const range = app.ActiveDocument.range.bind(app.ActiveDocument);
    app.ActiveDocument.Range = (start: number, end: number) => range(start + 1, end + 1);
    const error = await failure("edit_doc_text", { old_text: "Intro", new_text: "x" });
    expect(error.message).toContain("could not be located safely");
    expect(texts()[1]).toBe("Intro");
  });

  it("says when the occurrence does not exist", async () => {
    open();
    expect((await failure("edit_doc_text", { old_text: "Cats", new_text: "x", occurrence: 3 })).code).toBe("invalid_arguments");
  });
});

describe("edit_doc_paragraphs", () => {
  it("inserts after a paragraph, as body text when the one before is a heading", async () => {
    open();
    const result = await data("edit_doc_paragraphs", { operation: "insert", paragraph_index: 1, paragraphs: ["First", "Second"] });
    expect(texts().slice(0, 5)).toEqual(["Report", "Intro", "First", "Second", "The cat sat. The cat left."]);
    expect(styles().slice(1, 5)).toEqual(["Heading 1", "Normal", "Normal", "Normal"]);
    expect(result).toMatchObject({ first_paragraph_index: 2, last_paragraph_index: 3, inserted: 2 });
  });

  it("inserts before a paragraph, and at the end when no index is given", async () => {
    open();
    await data("edit_doc_paragraphs", { operation: "insert", paragraph_index: 0, position: "before", paragraphs: [{ text: "Cover", style: "Title" }] });
    expect(texts().slice(0, 2)).toEqual(["Cover", "Report"]);
    expect(styles()[0]).toBe("Title");
    await data("edit_doc_paragraphs", { operation: "insert", paragraphs: ["Last\nOne more"] });
    expect(texts().slice(-3)).toEqual(["The end", "Last", "One more"]);
    expect(styles().slice(-2)).toEqual(["Normal", "Normal"]);
  });

  it("asks for a style the document has", async () => {
    open();
    const error = await failure("edit_doc_paragraphs", { operation: "insert", paragraph_index: 2, paragraphs: [{ text: "x", style: "Nonsense" }] });
    expect(error.code).toBe("range_not_found");
  });

  it("replaces paragraphs one for one, keeping their style", async () => {
    open();
    await data("edit_doc_paragraphs", { operation: "replace", paragraph_index: 1, paragraphs: ["Beginning"] });
    expect(texts().slice(0, 3)).toEqual(["Report", "Beginning", "The cat sat. The cat left."]);
    expect(styles()[1]).toBe("Heading 1");
  });

  it("replaces with more paragraphs than there were, and with fewer", async () => {
    open();
    const grown = await data("edit_doc_paragraphs", { operation: "replace", paragraph_index: 5, count: 2, paragraphs: ["a", "b", "c"] });
    expect(texts().slice(5)).toEqual(["a", "b", "c"]);
    expect(grown).toMatchObject({ replaced: 2, inserted: 1 });
    const shrunk = await data("edit_doc_paragraphs", { operation: "replace", paragraph_index: 5, count: 3, paragraphs: ["only"] });
    expect(texts().slice(5)).toEqual(["only"]);
    expect(shrunk).toMatchObject({ replaced: 1, deleted: 2 });
  });

  it("deletes paragraphs, the last one by taking the mark before it", async () => {
    open();
    await data("edit_doc_paragraphs", { operation: "delete", paragraph_index: 2 });
    expect(texts().slice(1, 4)).toEqual(["Intro", "Details", "Facts"]);
    await data("edit_doc_paragraphs", { operation: "delete", paragraph_index: 4, count: 2 });
    expect(texts()).toEqual(["Report", "Intro", "Details", "Facts"]);
  });

  it("empties a document's only paragraph instead of removing it", async () => {
    open(["Alone"]);
    await data("edit_doc_paragraphs", { operation: "delete", paragraph_index: 0 });
    expect(texts()).toEqual([""]);
  });

  it("will not change paragraphs inside a table, or run past the end", async () => {
    open([{ text: "cell", style: "Normal", inTable: true }, "after"]);
    expect((await failure("edit_doc_paragraphs", { operation: "delete", paragraph_index: 0 })).message).toContain("inside a table");
    expect((await failure("edit_doc_paragraphs", { operation: "delete", paragraph_index: 1, count: 3 })).code).toBe("invalid_arguments");
    expect(texts()).toEqual(["cell", "after"]);
  });
});

describe("a tool WPS Writer does not have", () => {
  it("is refused by name", async () => {
    open();
    expect((await failure("read_connected_file", {})).code).toBe("unknown_tool");
  });
});
