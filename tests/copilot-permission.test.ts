import { describe, expect, it, vi } from "vitest";
import { copilotPermission } from "../providers/src/copilot/permission.js";

describe("copilotPermission", () => {
  it("lets the person decide a shell call in the pane, and passes the whole request for them to read", async () => {
    const request = { kind: "shell", fullCommandText: "winget install --id Python.Python.3.12" };
    const yes = vi.fn(async () => true);
    expect(await copilotPermission(request, false, yes)).toEqual({ kind: "approve-once" });
    expect(yes).toHaveBeenCalledWith(request);
    expect(await copilotPermission(request, false, async () => false)).toMatchObject({ kind: "reject", feedback: expect.stringContaining("shell") });
  });

  it("approves a url only with web search on, without asking", async () => {
    const ask = vi.fn(async () => false);
    expect(await copilotPermission({ kind: "url" }, true, ask)).toEqual({ kind: "approve-once" });
    expect(ask).not.toHaveBeenCalled();
    expect(await copilotPermission({ kind: "url" }, false, ask)).toMatchObject({ kind: "reject" });
  });

  it("refuses with a reason, so the CLI keeps the turn going, when nobody can be asked or asking fails", async () => {
    expect(await copilotPermission({ kind: "shell" }, false, undefined)).toMatchObject({ kind: "reject", feedback: expect.any(String) });
    expect(await copilotPermission({ kind: "shell" }, false, async () => { throw new Error("pane closed"); })).toMatchObject({ kind: "reject", feedback: expect.any(String) });
  });
});
