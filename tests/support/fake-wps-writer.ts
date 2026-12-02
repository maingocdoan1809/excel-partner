/**
 * A small in-memory stand-in for WPS Writer's `window.Application`, with only the object model the WPS Writer executors call.
 * A document is a list of paragraphs; positions count every character and one paragraph mark per paragraph, as Word's do. Typing a
 * paragraph mark into a paragraph splits it, and both halves keep its style (the mark carries the formatting); taking a mark away
 * joins the paragraph with the next, which keeps the style of the mark that is left.
 */
interface Para { text: string; style: string; inTable?: boolean }

export class FakeStyle { constructor(readonly NameLocal: string) {} }

const STYLES = ["Normal", "Heading 1", "Heading 2", "Title", "List Bullet"];

class FakeDoc {
  paras: Para[];
  TrackRevisions = false;
  Name = "fake.docx";
  FullName = "C:\\fake.docx";
  constructor(paras: Array<string | Para>) {
    this.paras = paras.map((p) => (typeof p === "string" ? { text: p, style: "Normal" } : p));
  }
  get length() { return this.paras.reduce((n, p) => n + p.text.length + 1, 0); }
  /** Which paragraph holds a position, and where in it. A position on a mark belongs to the paragraph it ends. */
  locate(position: number): { index: number; offset: number } {
    let at = 0;
    for (let i = 0; i < this.paras.length; i++) {
      const size = this.paras[i]!.text.length + 1;
      if (position < at + size || i === this.paras.length - 1) return { index: i, offset: Math.min(position - at, size - 1) };
      at += size;
    }
    return { index: 0, offset: 0 };
  }
  startOf(index: number) { return this.paras.slice(0, index).reduce((n, p) => n + p.text.length + 1, 0); }
  textBetween(start: number, end: number) { return this.paras.map((p) => `${p.text}\r`).join("").slice(start, end); }
  remove(start: number, end: number) {
    if (end <= start) return;
    const a = this.locate(start);
    const b = this.locate(end);
    const merged: Para = { ...this.paras[b.index]!, text: this.paras[a.index]!.text.slice(0, a.offset) + this.paras[b.index]!.text.slice(b.offset) };
    this.paras.splice(a.index, b.index - a.index + 1, merged);
  }
  insert(position: number, text: string) {
    if (text === "") return;
    const { index, offset } = this.locate(position);
    const para = this.paras[index]!;
    const parts = text.split("\r");
    const before = para.text.slice(0, offset);
    const after = para.text.slice(offset);
    const pieces = parts.map((part, i) => ({ ...para, text: (i === 0 ? before : "") + part + (i === parts.length - 1 ? after : "") }));
    this.paras.splice(index, 1, ...pieces);
  }
  get Paragraphs() {
    return { Count: this.paras.length, Item: (n: number) => this.paragraph(n - 1) };
  }
  paragraph(index: number) {
    const doc = this;
    const para = this.paras[index];
    if (!para) throw new Error("subscript out of range");
    return {
      get Range() { return doc.range(doc.startOf(index), doc.startOf(index) + para.text.length + 1); },
      get Style() { return new FakeStyle(para.style); },
      set Style(value: unknown) { para.style = value instanceof FakeStyle ? value.NameLocal : String(value); },
      get OutlineLevel() { const m = /^Heading (\d)$/.exec(para.style); return m ? Number(m[1]) : 10; },
    };
  }
  range(start: number, end: number) {
    const doc = this;
    return {
      get Start() { return start; },
      get End() { return end; },
      get Text() { return doc.textBetween(start, end); },
      set Text(value: string) { doc.remove(start, end); doc.insert(start, value); end = start + value.length; },
      Delete() { doc.remove(start, end); end = start; },
      InsertAfter(value: string) { doc.insert(end, value); end += value.length; },
      Information(what: number) { return what === 12 ? Boolean(doc.paras[doc.locate(start).index]?.inTable) : false; },
      ListFormat: { ListType: 0 },
    };
  }
  Range(start: number, end: number) { return this.range(start, end); }
  Styles = { Item: (key: string | number) => {
    const name = key === -1 ? "Normal" : String(key);
    if (!STYLES.includes(name)) throw new Error("the style does not exist");
    return new FakeStyle(name);
  } };
}

export class FakeWriterApplication {
  Name = "WPS Writer";
  Build = "1";
  ActiveDocument: FakeDoc;
  /** The selection: a range of the document. */
  private selected = { start: 0, end: 0 };
  constructor(paras: Array<string | Para>) { this.ActiveDocument = new FakeDoc(paras); }
  select(start: number, end: number) { this.selected = { start, end }; }
  get Selection() {
    const doc = this.ActiveDocument;
    const { start, end } = this.selected;
    return {
      Start: start,
      End: end,
      get Text() { return doc.textBetween(start, end); },
      get Style() { return new FakeStyle(doc.paras[doc.locate(start).index]!.style); },
      Paragraphs: { Count: doc.locate(Math.max(start, end - 1)).index - doc.locate(start).index + 1 },
    };
  }
}

const g = globalThis as { Application?: unknown };
export function installFakeWriter(paras: Array<string | Para>): FakeWriterApplication {
  const app = new FakeWriterApplication(paras);
  g.Application = app;
  return app;
}
export function uninstallFakeWriter(): void { delete g.Application; }
