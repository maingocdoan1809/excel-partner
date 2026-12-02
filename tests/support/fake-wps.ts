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
  Address() { return this.r1 === this.r2 && this.c1 === this.c2 ? `${colName(this.c1)}${this.r1}` : `${colName(this.c1)}${this.r1}:${colName(this.c2)}${this.r2}`; }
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
  ListObjects = { Count: 0 };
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
  Activate() { this.book.app.ActiveSheet = this; }
  Delete() { this.book.sheets.splice(this.book.sheets.indexOf(this), 1); }
}

export class FakeWorkbook {
  sheets: FakeSheet[] = [];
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
