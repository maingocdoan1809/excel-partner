import { afterEach, expect, it, vi } from "vitest";
import { createWpsDocumentBinding } from "../frontend/taskpane/wps/api.js";

afterEach(() => {
  vi.useRealTimers();
  vi.unstubAllGlobals();
});

it.each([
  ["excel", "ActiveWorkbook", "Workbooks", "xlsx"],
  ["word", "ActiveDocument", "Documents", "docx"],
  ["powerpoint", "ActivePresentation", "Presentations", "pptx"],
] as const)("keeps the %s pane bound to its file after a tab switch and Save As", (host, active, collection, extension) => {
  const first = { FullName: `C:\\first\\File.${extension}` };
  const second = { FullName: `C:\\second\\File.${extension}` };
  const files = [first, second];
  const app = { [active]: second, [collection]: { Count: files.length, Item: (index: number) => files[index - 1] } };
  vi.stubGlobal("Application", app);

  const rename = vi.fn();
  const pane = createWpsDocumentBinding();
  pane.bind(host, first.FullName, rename);
  expect(pane.document(host)).toBe(first);
  expect(pane.isActive(host)).toBe(false);

  first.FullName = `C:\\first\\Renamed.${extension}`;
  expect(pane.document(host)).toBe(first);
  expect(rename.mock.calls).toEqual([[first.FullName]]);
  app[active] = first;
  expect(pane.isActive(host)).toBe(true);
});

it("reuses each ribbon pane for its own file and removes the pane of a closed file", async () => {
  vi.useFakeTimers();
  const first = { Name: "Book1" };
  const second = { FullName: "C:\\Report.xlsx" };
  const files: Array<typeof first | typeof second> = [first, second];
  const panes = new Map<number, { ID: number; Visible: boolean; Delete: () => void }>();
  const createPane = vi.fn((_url: string) => {
    const id = panes.size + 1;
    const pane = { ID: id, Visible: false, Delete: () => { panes.delete(id); } };
    panes.set(id, pane);
    return pane;
  });
  const app = {
    Name: "Microsoft Excel",
    ActiveWorkbook: files[0],
    Workbooks: { get Count() { return files.length; }, Item: (index: number) => files[index - 1] },
    CreateTaskPane: createPane,
    GetTaskPane: (id: number) => panes.get(id),
  };
  const ribbon = {
    location: new URL("https://localhost:8765/addin/wps/index.html"),
    setInterval,
    clearInterval,
  };
  vi.stubGlobal("Application", app);
  vi.stubGlobal("window", ribbon);
  await import("../frontend/taskpane/wps/ribbon.js");
  const click = () => (ribbon as typeof ribbon & { OnAction(control: { Id: string }): void }).OnAction({ Id: "opOpenPane" });

  click();
  app.ActiveWorkbook = second;
  click();
  expect(createPane.mock.calls.map(([url]) => new URLSearchParams(new URL(url).hash.slice(1)).get("wpsDocument")))
    .toEqual([first.Name, second.FullName]);
  app.ActiveWorkbook = first;
  click();
  expect(createPane).toHaveBeenCalledTimes(2);
  expect(panes.get(1)?.Visible).toBe(false);
  expect(panes.get(2)?.Visible).toBe(true);

  files.shift();
  app.ActiveWorkbook = second;
  vi.advanceTimersByTime(2_000);
  expect(panes.has(1)).toBe(false);
  expect(panes.has(2)).toBe(true);
});
