/**
 * A small in-memory stand-in for WPS Presentation's `window.Application`, with only the object model the WPS Presentation executors
 * call: slides with a permanent SlideID, shapes with an Id, a notes page, layouts under a design, and the window's selection.
 */
export interface ShapeSpec { name: string; type?: number; text?: string; placeholder?: number; left?: number; top?: number; width?: number; height?: number; table?: string[][] }

export class FakeShape {
  Id: number;
  Name: string;
  Type: number;
  Left: number;
  Top: number;
  Width: number;
  Height: number;
  text: string | undefined;
  placeholder: number | undefined;
  table: string[][] | undefined;
  constructor(readonly slide: FakeSlide, id: number, spec: ShapeSpec) {
    this.Id = id;
    this.Name = spec.name;
    this.Type = spec.type ?? (spec.placeholder ? 14 : spec.table ? 19 : 1);
    this.Left = spec.left ?? 10;
    this.Top = spec.top ?? 20;
    this.Width = spec.width ?? 300;
    this.Height = spec.height ?? 50;
    this.text = spec.text;
    this.placeholder = spec.placeholder;
    this.table = spec.table;
  }
  get ZOrderPosition() { return this.slide.shapes.indexOf(this) + 1; }
  get Parent() { return this.slide; }
  get HasTextFrame() { return this.text !== undefined; }
  get PlaceholderFormat() { if (this.placeholder === undefined) throw new Error("not a placeholder"); return { Type: this.placeholder }; }
  get TextFrame() {
    const shape = this;
    if (this.text === undefined) throw new Error("no text frame");
    return { TextRange: { get Text() { return shape.text ?? ""; }, set Text(value: string) { shape.text = value; } } };
  }
  get Table() {
    const rows = this.table;
    if (!rows) throw new Error("not a table");
    return { Rows: { Count: rows.length }, Columns: { Count: rows[0]!.length }, Cell: (r: number, c: number) => ({ Shape: { TextFrame: { TextRange: { Text: rows[r - 1]![c - 1] } } } }) };
  }
}

export class FakeLayout {
  constructor(public Name: string, readonly placeholders: ShapeSpec[]) {}
  /** The placeholders of the layout, which are shapes like any other. */
  get Shapes() {
    const shapes = this.placeholders.map((spec, i) => new FakeShape(new FakeSlide(null as never, 0, this, []), i + 1, spec));
    return { Count: shapes.length, Item: (n: number) => shapes[n - 1] };
  }
}

export class FakeSlide {
  shapes: FakeShape[] = [];
  notes: string | null = "";
  nextId = 2;
  constructor(readonly deck: FakePresentation, readonly SlideID: number, public layout: FakeLayout, specs: ShapeSpec[]) {
    for (const spec of specs) this.shapes.push(new FakeShape(this, this.nextId++, spec));
  }
  get CustomLayout() { return this.layout; }
  get Shapes() { return { Count: this.shapes.length, Item: (n: number) => { const s = this.shapes[n - 1]; if (!s) throw new Error("subscript out of range"); return s; } }; }
  get NotesPage() {
    const slide = this;
    if (slide.notes === null) throw new Error("no notes page");
    return { Shapes: { Placeholders: { Item: (n: number) => {
      if (n !== 2) throw new Error("subscript out of range");
      return { TextFrame: { TextRange: { get Text() { return slide.notes ?? ""; }, set Text(value: string) { slide.notes = value; } } } };
    } } } };
  }
  Duplicate() {
    const copy = new FakeSlide(this.deck, this.deck.nextSlideId++, this.layout, []);
    copy.shapes = this.shapes.map((s) => Object.assign(new FakeShape(copy, s.Id, { name: s.Name }), s, { slide: copy }));
    copy.notes = this.notes;
    this.deck.slides.splice(this.deck.slides.indexOf(this) + 1, 0, copy);
    return { Count: 1, Item: () => copy };
  }
  MoveTo(position: number) {
    this.deck.slides.splice(this.deck.slides.indexOf(this), 1);
    this.deck.slides.splice(position - 1, 0, this);
  }
  Delete() { this.deck.slides.splice(this.deck.slides.indexOf(this), 1); }
}

export class FakePresentation {
  Name = "fake.pptx";
  FullName = "C:\\fake.pptx";
  slides: FakeSlide[] = [];
  nextSlideId = 256;
  layouts = [
    new FakeLayout("Title Slide", [{ name: "Title 1", placeholder: 3, text: "" }, { name: "Subtitle 2", placeholder: 4, text: "" }]),
    new FakeLayout("Title and Content", [{ name: "Title 1", placeholder: 1, text: "" }, { name: "Content 2", placeholder: 2, text: "" }]),
  ];
  PageSetup = { SlideWidth: 960, SlideHeight: 540 };
  get Slides() {
    return {
      Count: this.slides.length,
      Item: (n: number) => { const s = this.slides[n - 1]; if (!s) throw new Error("subscript out of range"); return s; },
      AddSlide: (index: number, layout: FakeLayout) => {
        const slide = new FakeSlide(this, this.nextSlideId++, layout, layout.placeholders);
        this.slides.splice(index - 1, 0, slide);
        return slide;
      },
    };
  }
  get Designs() {
    const list = { Count: this.layouts.length, Item: (n: number) => this.layouts[n - 1] };
    return { Count: 1, Item: () => ({ Name: "Office Theme", SlideMaster: { CustomLayouts: list } }) };
  }
}

export class FakePresentationApplication {
  Name = "WPS Presentation";
  Build = "1";
  ActivePresentation = new FakePresentation();
  viewSlide: FakeSlide | null = null;
  selection: { Type: number; slides?: FakeSlide[]; shapes?: FakeShape[] } = { Type: 0 };
  get ActiveWindow() {
    const sel = this.selection;
    const list = <T,>(items: T[] = []) => ({ Count: items.length, Item: (n: number) => items[n - 1] });
    return { View: { Slide: this.viewSlide }, Selection: { Type: sel.Type, SlideRange: list(sel.slides), ShapeRange: list(sel.shapes) } };
  }
  addSlide(layout: number, specs: ShapeSpec[], notes: string | null = ""): FakeSlide {
    const deck = this.ActivePresentation;
    const slide = new FakeSlide(deck, deck.nextSlideId++, deck.layouts[layout]!, specs);
    slide.notes = notes;
    deck.slides.push(slide);
    this.viewSlide ??= slide;
    return slide;
  }
}

const g = globalThis as { Application?: unknown };
export function installFakePresentation(): FakePresentationApplication {
  const app = new FakePresentationApplication();
  g.Application = app;
  return app;
}
export function uninstallFakePresentation(): void { delete g.Application; }
