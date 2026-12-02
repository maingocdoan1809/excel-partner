import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { strToU8, zipSync } from "fflate";
import { attachmentPath, createAttachment } from "../bridge/src/attachments.js";
import { OfficeRuntime } from "../bridge/src/office-runtime.js";
import { ScratchFiles } from "../bridge/src/scratch-files.js";
import { WorkbookSessions } from "../bridge/src/workbook-sessions.js";
import { ClientInfoSchema, type ToolResult } from "../protocol/src/index.js";

const limits = { maxReadCells: 100_000, maxWriteCells: 100_000, maxSheets: 10, maxSelectionCells: 1000 };
const png = Buffer.from([137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 0]);
const xlsx = Buffer.from(zipSync({
  "xl/workbook.xml": strToU8('<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Main" sheetId="1" r:id="rId1"/></sheets></workbook>'),
  "xl/_rels/workbook.xml.rels": strToU8('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>'),
  "xl/worksheets/sheet1.xml": strToU8('<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>'),
}));

let dir: string;
beforeEach(() => { dir = fs.mkdtempSync(path.join(os.tmpdir(), "scratch-test-")); });
afterEach(() => fs.rmSync(dir, { recursive: true, force: true }));

function setup(localFiles: boolean) {
  const sessions = new WorkbookSessions({ ttlMs: 60_000 });
  const session = sessions.create("conn-local-files", { host: "excel", runtime: localFiles ? "wps" : "office", ...(localFiles ? { localFiles: true } : {}) });
  const gateway = new OfficeRuntime(sessions, limits, 1000);
  gateway.scratch = new ScratchFiles(path.join(dir, "scratch"));
  const requestTool = vi.spyOn(session, "requestTool");
  return { session, gateway, requestTool, scratch: path.join(dir, "scratch") };
}
const ok = (data: unknown = {}): ToolResult => ({ ok: true, data });

describe("a pane that opens files by path", () => {
  it("is announced by clientInfo.localFiles", () => {
    expect(ClientInfoSchema.parse({ localFiles: true }).localFiles).toBe(true);
    expect(ClientInfoSchema.parse({}).localFiles).toBeUndefined();
    const sessions = new WorkbookSessions({ ttlMs: 60_000 });
    expect(sessions.create("conn-runtime-wps", { host: "excel", runtime: "wps" }).toolGroups().runtime).toBe("wps");
    expect(sessions.create("conn-runtime-office", { host: "excel" }).toolGroups().runtime).toBeUndefined();
  });

  it("gets a picture as a file that is there during the call and gone after it", async () => {
    const { session, gateway, requestTool, scratch } = setup(true);
    let seen: Record<string, unknown> = {};
    let bytes: Buffer | null = null;
    requestTool.mockImplementation(async (_tool, args) => {
      seen = args as Record<string, unknown>;
      bytes = fs.readFileSync(String(seen.imagePath));
      return ok({ inserted: true });
    });
    const result = await gateway.invoke({ sessionId: session.id, tool: "insert_image", args: { source: `data:image/png;base64,${png.toString("base64")}` } });
    expect(result.ok).toBe(true);
    expect(seen).toMatchObject({ imageBase64: "", mimeType: "image/png" });
    expect(String(seen.imagePath).startsWith(scratch)).toBe(true);
    expect(String(seen.imagePath).endsWith(".png")).toBe(true);
    expect(bytes).toEqual(png);
    expect(fs.existsSync(String(seen.imagePath))).toBe(false);
  });

  it("gets a workbook as a file, and the file is removed even when the pane fails", async () => {
    const { session, gateway, requestTool } = setup(true);
    const book = createAttachment("book.xlsx", xlsx);
    session.attachments.set(book.id, book);
    let seen: Record<string, unknown> = {};
    requestTool.mockImplementation(async (_tool, args) => { seen = args as Record<string, unknown>; return { ok: false, error: { code: "office_error", message: "no" } }; });
    const result = await gateway.invoke({ sessionId: session.id, tool: "insert_sheets_from_file", args: { path: attachmentPath(book.id) } });
    expect(result.ok).toBe(false);
    expect(seen).toMatchObject({ fileBase64: "", sheets: ["Main"] });
    expect(String(seen.filePath).endsWith(".xlsx")).toBe(true);
    expect(fs.existsSync(String(seen.filePath))).toBe(false);
  });

  it("returns the picture it wrote for read_range_image as the image every pane returns", async () => {
    const { session, gateway, requestTool } = setup(true);
    requestTool.mockImplementation(async (_tool, args) => {
      const exportPath = String((args as { exportPath?: string }).exportPath);
      fs.writeFileSync(exportPath, png);
      return ok({ sheet: "Data", address: "A1:B2", image: { mimeType: "image/png", path: exportPath } });
    });
    const result = await gateway.invoke({ sessionId: session.id, tool: "read_range_image", args: { address: "A1:B2" } });
    expect(result).toMatchObject({ ok: true, data: { sheet: "Data", address: "A1:B2", image: { mimeType: "image/png", data: png.toString("base64") } } });
    expect(fs.readdirSync(path.join(dir, "scratch"))).toEqual([]);
  });

  it("reads only the path it handed out", async () => {
    const { session, gateway, requestTool } = setup(true);
    const secret = path.join(dir, "secret.txt");
    fs.writeFileSync(secret, "private");
    requestTool.mockResolvedValue(ok({ image: { mimeType: "image/png", path: secret } }));
    const result = await gateway.invoke({ sessionId: session.id, tool: "read_range_image", args: { address: "A1" } });
    expect(JSON.stringify(result)).not.toContain(Buffer.from("private").toString("base64"));
    expect(result).toMatchObject({ ok: true, data: { image: { path: secret } } });
  });

  it("is told when nothing was written, and when the picture is too large", async () => {
    const { session, gateway, requestTool } = setup(true);
    requestTool.mockImplementation(async (_tool, args) => ok({ image: { mimeType: "image/png", path: (args as { exportPath: string }).exportPath } }));
    expect(await gateway.invoke({ sessionId: session.id, tool: "read_range_image", args: { address: "A1" } })).toMatchObject({ ok: false, error: { code: "office_error" } });
    requestTool.mockImplementation(async (_tool, args) => {
      const exportPath = (args as { exportPath: string }).exportPath;
      fs.writeFileSync(exportPath, Buffer.alloc(1_200_000));
      return ok({ image: { mimeType: "image/png", path: exportPath } });
    });
    expect(await gateway.invoke({ sessionId: session.id, tool: "read_range_image", args: { address: "A1" } })).toMatchObject({ ok: false, error: { code: "size_limit_exceeded" } });
  });
});

describe("a pane that does not", () => {
  it("is handed the same base64 as before and no path", async () => {
    const { session, gateway, requestTool, scratch } = setup(false);
    requestTool.mockResolvedValue(ok());
    await gateway.invoke({ sessionId: session.id, tool: "insert_image", args: { source: `data:image/png;base64,${png.toString("base64")}` } });
    expect(requestTool.mock.calls[0]![1]).toMatchObject({ imageBase64: png.toString("base64") });
    expect(requestTool.mock.calls[0]![1]).not.toHaveProperty("imagePath");
    await gateway.invoke({ sessionId: session.id, tool: "read_range_image", args: { address: "A1" } });
    expect(requestTool.mock.calls[1]![1]).not.toHaveProperty("exportPath");
    expect(fs.existsSync(scratch)).toBe(false);
  });
});

describe("scratch files", () => {
  it("sweep what a crash left behind when the bridge starts", () => {
    const folder = path.join(dir, "old");
    fs.mkdirSync(folder);
    fs.writeFileSync(path.join(folder, "left.png"), "x");
    new ScratchFiles(folder);
    expect(fs.readdirSync(folder)).toEqual([]);
  });
});
