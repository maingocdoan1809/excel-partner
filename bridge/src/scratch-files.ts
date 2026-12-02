import { randomBytes } from "node:crypto";
import fs from "node:fs";
import path from "node:path";

/**
 * Files the bridge hands to a pane that can open files by path (`clientInfo.localFiles`: WPS can, the Office.js pane cannot). A
 * picture or a workbook goes in as a file instead of as base64, and a picture the pane renders comes back as a file. Each file
 * lives for one tool call; whatever a crash leaves behind is swept at the next start.
 */
export class ScratchFiles {
  constructor(readonly dir: string) {
    this.sweep();
  }

  /** A path for a file that does not exist yet, for the pane to write. */
  reserve(extension: string): string {
    fs.mkdirSync(this.dir, { recursive: true });
    return path.join(this.dir, `${randomBytes(12).toString("hex")}${extension}`);
  }

  write(bytes: Uint8Array, extension: string): string {
    const file = this.reserve(extension);
    fs.writeFileSync(file, bytes);
    return file;
  }

  /** What the pane wrote at `file`, or null when it wrote nothing there. Only a path this object handed out is read. */
  read(file: string, issued: readonly string[], maxBytes: number): Buffer | null {
    if (!issued.includes(file) || !fs.existsSync(file)) return null;
    if (fs.statSync(file).size > maxBytes) throw new RangeError(`the file is over ${maxBytes} bytes`);
    return fs.readFileSync(file);
  }

  remove(files: readonly string[]): void {
    for (const file of files) fs.rmSync(file, { force: true });
  }

  private sweep(): void {
    try { for (const name of fs.readdirSync(this.dir)) fs.rmSync(path.join(this.dir, name), { force: true }); } catch { /* no folder yet */ }
  }
}
