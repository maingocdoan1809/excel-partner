/**
 * A small in-memory stand-in for WPS Spreadsheets' `window.Application`, with only the object model the WPS executors call.
 * It follows what the real WPS does where that matters to the tools: `Address` is a method, a lone cell reads as a value and
 * several as a grid, empty cells read as null, and assigning null to a cell empties it.
 */
type Cell = { v: unknown; f?: string };

import { columnToNumber as colNumber, numberToColumn as colName } from "../../protocol/src/index.js";

function parse(address: string): [number, number, number, number] {
  const m = /^\$?([A-Za-z]+)\$?(\d+)(?::\$?([A-Za-z]+)\$?(\d+))?$/.exec(address);
  if (!m) throw new Error(`bad address ${address}`);
  const c1 = colNumber(m[1]!), r1 = Number(m[2]);
  return [r1, c1, m[4] ? Number(m[4]) : r1, m[3] ? colNumber(m[3]) : c1];
}

export class FakeRange {
  constructor(readonly sheet: FakeSheet, readonly r1: number, readonly c1: number, readonly r2: number, readonly c2: number) {}
  /** Formatting is kept per address on the sheet (every `Range(...)` call is a new object), so a test can read what a tool set. */
  get meta(): Record<string, any> { return this.sheet.meta(this.Address()); }
  get Worksheet() { return this.sheet; }
  get Font() { return (this.meta.Font ??= {}); }
  get Interior() { return (this.meta.Interior ??= {}); }
  get Borders() { const meta = this.meta; return { Item: (edge: number) => ((meta.borders ??= {})[edge] ??= {}), LineStyle: 0 }; }
  get NumberFormat() { return this.meta.NumberFormat; }
  set NumberFormat(value: unknown) { this.meta.NumberFormat = value; }
  get HorizontalAlignment() { return this.meta.HorizontalAlignment; }
  set HorizontalAlignment(value: unknown) { this.meta.HorizontalAlignment = value; }
  get WrapText() { return this.meta.WrapText; }
  set WrapText(value: unknown) { this.meta.WrapText = value; }
  get EntireColumn() { const meta = this.meta; return { set ColumnWidth(value: number) { meta.ColumnWidth = value; }, get ColumnWidth() { return meta.ColumnWidth; }, AutoFit() { meta.autofitColumns = true; } }; }
  get EntireRow() { const meta = this.meta; return { set RowHeight(value: number) { meta.RowHeight = value; }, get RowHeight() { return meta.RowHeight; }, AutoFit() { meta.autofitRows = true; } }; }
  get Left() { return (this.c1 - 1) * 64; }
  get Top() { return (this.r1 - 1) * 20; }
  get Width() { return (this.c2 - this.c1 + 1) * 64; }
  get Height() { return (this.r2 - this.r1 + 1) * 20; }
  get Validation() { return this.sheet.validations(this.Address()); }
  get FormatConditions() { return this.sheet.conditions(this.Address()); }
  CopyPicture() { this.sheet.book.app.CutCopyMode = 1; this.sheet.book.app.events.push("copy"); }
  AddComment(text: string) { this.meta.comment = text; }
  ClearComments() { delete this.meta.comment; }
  Select() { this.sheet.book.app.Selection = this; }
  get Row() { return this.r1; }
  get Column() { return this.c1; }
  get Rows() { return { Count: this.r2 - this.r1 + 1 }; }
  get Columns() { return { Count: this.c2 - this.c1 + 1 }; }
  get Cells() { return { Item: (r: number, c: number) => new FakeRange(this.sheet, this.r1 + r - 1, this.c1 + c - 1, this.r1 + r - 1, this.c1 + c - 1), Count: this.Rows.Count * this.Columns.Count }; }
  private each<T>(read: (cell: Cell | undefined) => T): T[][] {
    const out: T[][] = [];
    for (let r = this.r1; r <= this.r2; r++) { const row: T[] = []; for (let c = this.c1; c <= this.c2; c++) row.push(read(this.sheet.cells.get(`${r},${c}`))); out.push(row); }
    return out;
  }
  private single<T>(grid: T[][]): T | T[][] { return this.Rows.Count * this.Columns.Count === 1 ? grid[0]![0]! : grid; }
  get Value2() { return this.single(this.each((cell) => (cell ? cell.v : null))); }
  set Value2(value: unknown) {
    const grid = Array.isArray(value) ? (value as unknown[][]) : [[value]];
    for (let r = 0; r < this.Rows.Count; r++) for (let c = 0; c < this.Columns.Count; c++) {
      const v = grid[r]?.[c];
      const key = `${this.r1 + r},${this.c1 + c}`;
      if (v === null || v === undefined || v === "") this.sheet.cells.delete(key);
      else if (typeof v === "string" && v.startsWith("=")) this.sheet.cells.set(key, { v: this.sheet.evaluate(v), f: v });
      else this.sheet.cells.set(key, { v });
    }
  }
  get Formula() { return this.single(this.each((cell) => (cell ? (cell.f ?? String(cell.v)) : ""))); }
  set Formula(value: unknown) { this.Value2 = value; }
  get Text() { const v = this.Value2; return v === null ? "" : String(v); }
  get Areas() { return { Count: 1, Item: () => this }; }
  /** The first cell the formula reads: enough to follow one step of a trace. */
  get DirectPrecedents() {
    const ref = /\b([A-Z]+\d+)\b/.exec(String((this.sheet.cells.get(`${this.r1},${this.c1}`)?.f ?? "")).slice(1));
    if (!ref) throw new Error("no precedents");
    return this.sheet.Range(ref[1]!);
  }
  get DirectDependents(): never { throw new Error("no dependents"); }
  Address(_row?: boolean, _column?: boolean, _style?: number, external?: boolean) { const local = this.local(); return external ? `[fake.xlsx]${this.sheet.Name}!${local}` : local; }
  private local() { return this.r1 === this.r2 && this.c1 === this.c2 ? `${colName(this.c1)}${this.r1}` : `${colName(this.c1)}${this.r1}:${colName(this.c2)}${this.r2}`; }
  ClearContents() { this.Value2 = this.each(() => null); }
  Clear() { this.ClearContents(); }
  ClearFormats() { /* formats are not modelled */ }
  Merge() { this.sheet.merged.push(this.Address()); }
  UnMerge() { this.sheet.merged = this.sheet.merged.filter((address) => address !== this.Address()); }
  SpecialCells(): null { return null; }
  Copy(destination?: FakeRange) {
    if (!destination) return;
    const source = this.each((cell) => cell?.v ?? null);
    for (let r = 0; r < destination.Rows.Count; r++) for (let c = 0; c < destination.Columns.Count; c++) {
      destination.Cells.Item(r + 1, c + 1).Value2 = source[r % source.length]![c % source[0]!.length];
    }
  }
}

export class FakeSheet {
  cells = new Map<string, Cell>();
  merged: string[] = [];
  Visible = -1;
  tables: any[] = [];
  get ListObjects() {
    const sheet = this;
    return {
      get Count() { return sheet.tables.length; },
      Item: (i: number) => sheet.tables[i - 1],
      Add: (_source: number, range: FakeRange, _link: unknown, headers: number) => {
        const table: any = { Name: `Table${sheet.tables.length + 1}`, Range: range, headers, ShowTotals: false, ShowAutoFilter: true, ShowTableStyleRowStripes: true, TableStyle: "TableStyleMedium2", Unlist() { sheet.tables.splice(sheet.tables.indexOf(table), 1); table.unlisted = true; }, Delete() { sheet.tables.splice(sheet.tables.indexOf(table), 1); }, Resize(next: FakeRange) { table.Range = next; } };
        sheet.tables.push(table);
        return table;
      },
    };
  }
  shapeList: any[] = [];
  private shapeIds = 0;
  get Shapes() {
    const sheet = this;
    const make = (props: Record<string, unknown>) => {
      const shape: any = {
        Id: ++sheet.shapeIds, Rotation: 0, Connector: false, Fill: { ForeColor: {} }, Line: { ForeColor: {}, Visible: true },
        TextFrame2: { VerticalAnchor: 0, TextRange: { Text: "", Font: { Fill: { ForeColor: {} } }, ParagraphFormat: {} } },
        ConnectorFormat: { BeginConnected: false, EndConnected: false, Type: 1, BeginConnect(target: any, site: number) { Object.assign(this, { BeginConnected: true, BeginConnectedShape: target, BeginConnectionSite: site }); }, EndConnect(target: any, site: number) { Object.assign(this, { EndConnected: true, EndConnectedShape: target, EndConnectionSite: site }); } },
        Delete() { sheet.shapeList.splice(sheet.shapeList.indexOf(shape), 1); },
        ...props,
      };
      sheet.shapeList.push(shape);
      return shape;
    };
    return {
      get Count() { return sheet.shapeList.length; },
      Item: (i: number) => sheet.shapeList[i - 1],
      AddShape: (AutoShapeType: number, Left: number, Top: number, Width: number, Height: number) => make({ Name: `Shape ${sheet.shapeIds + 1}`, Type: 1, AutoShapeType, Left, Top, Width, Height }),
      AddPicture: (path: string, _link: boolean, _save: boolean, Left: number, Top: number, Width: number, Height: number) => make({ Name: `Picture ${sheet.shapeIds + 1}`, Type: 13, path, Left, Top, Width: Width > 0 ? Width : 300, Height: Height > 0 ? Height : 200 }),
      AddTextbox: (_o: number, Left: number, Top: number, Width: number, Height: number) => make({ Name: `TextBox ${sheet.shapeIds + 1}`, Type: 17, Left, Top, Width, Height }),
      AddLine: (x1: number, y1: number, x2: number, y2: number) => make({ Name: `Line ${sheet.shapeIds + 1}`, Type: 9, Connector: true, Left: Math.min(x1, x2), Top: Math.min(y1, y2), Width: Math.abs(x2 - x1), Height: Math.abs(y2 - y1) }),
      AddConnector: (type: number, x1: number, y1: number, x2: number, y2: number) => { const line = make({ Name: `Connector ${sheet.shapeIds + 1}`, Type: 9, Connector: true, Left: Math.min(x1, x2), Top: Math.min(y1, y2), Width: Math.abs(x2 - x1), Height: Math.abs(y2 - y1) }); line.ConnectorFormat.Type = type; return line; },
    };
  }
  PageSetup: Record<string, any> = {};
  HPageBreaks = { Add: (cell: FakeRange) => { (this.breaks ??= []).push(`h${cell.Row}`); } };
  VPageBreaks = { Add: (cell: FakeRange) => { (this.breaks ??= []).push(`v${cell.Column}`); } };
  breaks?: string[];
  ResetAllPageBreaks() { this.breaks = []; }
  get Names() {
    const sheet = this;
    return { Add: (Name: string, RefersTo: string) => sheet.book.Names.Add(`${sheet.Name}!${Name}`, RefersTo) };
  }
  StandardWidth = 8.43;
  StandardHeight = 15;
  charts: Array<{ Name: string; Left: number; Top: number; Width: number; Height: number; Delete(): void; Chart: Record<string, any> }> = [];
  private metas = new Map<string, Record<string, any>>();
  private rules = new Map<string, any>();
  private checks = new Map<string, any>();
  meta(address: string): Record<string, any> { let meta = this.metas.get(address); if (!meta) this.metas.set(address, meta = {}); return meta; }
  /** The VBA `FormatConditions` of a range: every rule added is kept in `items`. */
  conditions(address: string) {
    let rules = this.rules.get(address);
    if (rules) return rules;
    const make = (kind: string, extra: Record<string, unknown> = {}) => { const item = { kind, Type: 1, Priority: rules.items.length + 1, Interior: {}, Font: {}, AppliesTo: { Address: () => address }, ...extra }; rules.items.push(item); return item; };
    rules = {
      items: [] as any[],
      get Count() { return rules.items.length; },
      Item: (i: number) => rules.items[i - 1],
      Delete: () => { rules.items.length = 0; },
      Add: (type: number, operator: number, formula1: string, formula2?: string) => make("add", { Type: type, Operator: operator, Formula1: formula1, Formula2: formula2 }),
      AddDatabar: () => make("dataBar", { Type: 4, BarColor: {}, ShowValue: true }),
      AddColorScale: () => { const criteria: Record<number, any> = {}; return make("colorScale", { Type: 3, ColorScaleCriteria: { Item: (i: number) => (criteria[i] ??= { FormatColor: {} }) }, criteria }); },
      AddTop10: () => make("top10", { Type: 5 }),
      AddUniqueValues: () => make("unique", { Type: 8 }),
    };
    this.rules.set(address, rules);
    return rules;
  }
  /** The VBA `Validation` of a range. */
  validations(address: string) {
    let check = this.checks.get(address);
    if (check) return check;
    check = {
      Add(type: number, alertStyle: number, operator: number, formula1: string, formula2?: string) { Object.assign(check, { Type: type, AlertStyle: alertStyle, Operator: operator, Formula1: formula1, Formula2: formula2 }); },
      Delete() { for (const key of ["Type", "AlertStyle", "Operator", "Formula1", "Formula2"]) delete check[key]; },
    };
    this.checks.set(address, check);
    return check;
  }
  ChartObjects() {
    const sheet = this;
    return {
      get Count() { return sheet.charts.length; },
      Item: (key: string | number) => sheet.charts[typeof key === "number" ? key - 1 : sheet.charts.findIndex((c) => c.Name === key)],
      Add: (Left: number, Top: number, Width: number, Height: number) => {
        sheet.book.app.events.push("chart");
        const chart: Record<string, any> = { SetSourceData(range: FakeRange, plotBy?: number) { chart.source = range.Address(); chart.plotBy = plotBy; }, ChartTitle: {}, Legend: {}, Paste() { chart.pasted = true; }, Export(path: string, type: string) { sheet.book.app.exported.push({ path, type, pasted: Boolean(chart.pasted) }); }, Axes: (n: number) => ((chart.axes ??= {})[n] ??= { AxisTitle: {} }) };
        const holder = { Name: `Chart ${sheet.charts.length + 1}`, Left, Top, Width, Height, Chart: chart, Activate() { /* nothing to show */ }, Delete() { sheet.charts.splice(sheet.charts.indexOf(holder), 1); } };
        sheet.charts.push(holder);
        return holder;
      },
    };
  }
  constructor(readonly book: FakeWorkbook, public Name: string) {}
  get Index() { return this.book.sheets.indexOf(this) + 1; }
  /** Enough formula support for `=A1*2`-style tests: a number reference times a number, else the formula text. */
  evaluate(formula: string): unknown { const m = /^=([A-Z]+\d+)\*(\d+)$/.exec(formula); return m ? Number(this.Range(m[1]!).Value2) * Number(m[2]) : formula; }
  Range(first: string | FakeRange, last?: FakeRange) {
    if (typeof first !== "string") return new FakeRange(this, first.r1, first.c1, last!.r2, last!.c2);
    const [r1, c1, r2, c2] = parse(first);
    return new FakeRange(this, r1, c1, r2, c2);
  }
  get Cells() { return { Item: (r: number, c: number) => new FakeRange(this, r, c, r, c) }; }
  get UsedRange() {
    const keys = [...this.cells.keys()].map((key) => key.split(",").map(Number) as [number, number]);
    if (keys.length === 0) return new FakeRange(this, 1, 1, 1, 1);
    return new FakeRange(this, Math.min(...keys.map((k) => k[0])), Math.min(...keys.map((k) => k[1])), Math.max(...keys.map((k) => k[0])), Math.max(...keys.map((k) => k[1])));
  }
  Activate() { this.book.app.ActiveSheet = this; this.book.app.ActiveWorkbook = this.book; }
  /** `Copy(Before)` or `Copy(undefined, After)`: the copy goes into the workbook of the sheet it is placed next to and becomes the active sheet. */
  Copy(before?: FakeSheet, after?: FakeSheet) {
    const anchor = before ?? after;
    if (!anchor) throw new Error("no place for the copy");
    const book = anchor.book;
    const copy = new FakeSheet(book, this.Name);
    for (const [key, cell] of this.cells) copy.cells.set(key, { ...cell });
    let name = copy.Name;
    for (let n = 2; book.sheets.some((s) => s.Name === name); n++) name = `${this.Name} (${n})`;
    copy.Name = name;
    book.sheets.splice(book.sheets.indexOf(anchor) + (before ? 0 : 1), 0, copy);
    this.book.app.ActiveWorkbook = book;
    this.book.app.ActiveSheet = copy;
  }
  Delete() { this.book.sheets.splice(this.book.sheets.indexOf(this), 1); }
}

export class FakeWorkbook {
  sheets: FakeSheet[] = [];
  closed = false;
  Close() { this.closed = true; }
  Activate() { this.app.ActiveWorkbook = this; this.app.ActiveSheet = this.sheets[0]!; }
  private named: Array<{ Name: string; RefersTo: string; Visible: boolean; Comment?: string; Delete(): void }> = [];
  IconSets = { Item: (n: number) => ({ icon: n }) };
  /** WPS reports a sheet-scoped name as `Sheet!Name`, so one collection holds both kinds. */
  get Names() {
    const book = this;
    return {
      get Count() { return book.named.length; },
      Item: (i: number) => book.named[i - 1],
      Add: (Name: string, RefersTo: string) => { const item = { Name, RefersTo, Visible: true, Delete() { book.named.splice(book.named.indexOf(item), 1); } }; book.named.push(item); return item; },
    };
  }
  Name = "fake.xlsx";
  FullName = "C:\\fake.xlsx";
  constructor(readonly app: FakeApplication) {}
  get Worksheets() {
    return {
      Count: this.sheets.length,
      Item: (key: string | number) => {
        const sheet = typeof key === "number" ? this.sheets[key - 1] : this.sheets.find((s) => s.Name === key);
        if (!sheet) throw new Error("subscript out of range");
        return sheet;
      },
      Add: () => { const sheet = new FakeSheet(this, `Sheet${this.sheets.length + 1}`); this.sheets.push(sheet); return sheet; },
    };
  }
}

export class FakeApplication {
  Name = "Microsoft Excel";
  Build = "1";
  DisplayAlerts = true;
  CutCopyMode: unknown = false;
  ActiveWorkbook: FakeWorkbook;
  ActiveSheet: FakeSheet;
  Selection: FakeRange;
  /** Workbooks that exist on disk and are not open yet, by path. */
  closedWorkbooks = new Map<string, FakeWorkbook>();
  exported: Array<{ path: string; type: string; pasted: boolean }> = [];
  /** The order of calls a test cares about. */
  events: string[] = [];
  addClosedWorkbook(path: string, sheetNames: string[]): FakeWorkbook {
    const book = new FakeWorkbook(this);
    book.FullName = path;
    for (const name of sheetNames) book.sheets.push(new FakeSheet(book, name));
    this.closedWorkbooks.set(path, book);
    return book;
  }
  get Workbooks() {
    return { Open: (path: string) => { const book = this.closedWorkbooks.get(path); if (!book) throw new Error("file not found"); this.ActiveWorkbook = book; this.ActiveSheet = book.sheets[0]!; return book; } };
  }
  ActiveWindow = { View: 1, Zoom: 100, DisplayGridlines: true, DisplayHeadings: true };
  constructor(sheetNames = ["Sheet1"]) {
    this.ActiveWorkbook = new FakeWorkbook(this);
    for (const name of sheetNames) this.ActiveWorkbook.sheets.push(new FakeSheet(this.ActiveWorkbook, name));
    this.ActiveSheet = this.ActiveWorkbook.sheets[0]!;
    this.Selection = this.ActiveSheet.Range("A1");
  }
  Intersect(a: FakeRange, b: FakeRange) {
    const r1 = Math.max(a.r1, b.r1), c1 = Math.max(a.c1, b.c1), r2 = Math.min(a.r2, b.r2), c2 = Math.min(a.c2, b.c2);
    return r1 > r2 || c1 > c2 ? null : new FakeRange(a.sheet, r1, c1, r2, c2);
  }
}

const g = globalThis as { Application?: unknown };
export function installFakeWps(sheetNames?: string[]): FakeApplication {
  const app = new FakeApplication(sheetNames);
  g.Application = app;
  return app;
}
export function uninstallFakeWps(): void { delete g.Application; }
