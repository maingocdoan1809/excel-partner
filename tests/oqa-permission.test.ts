import { describe, expect, it } from "vitest";
import { AGENT_BUILTIN_TOOLS, isOqaCommand } from "../providers/src/copilot/oqa-permission.js";

describe("isOqaCommand", () => {
  it("never exposes powershell in Copilot built-in tools", () => {
    expect(AGENT_BUILTIN_TOOLS).not.toContain("powershell");
  });
  it.each([
    "oqa next --ws astragate --session 20261202-115618-ab18",
    "oqa wait --until dispatch --timeout 30",
    "python3 /home/u/.agents/skills/odoo-test/oqa.py next --ws a",
    'C:\\Users\\u\\.odoo-test\\venv\\Scripts\\python.exe C:\\Users\\u\\skills\\odoo-test\\oqa.py next --ws a',
    "wsl.exe -e /home/u/.odoo-test/venv/bin/python /home/u/.agents/skills/odoo-test/oqa.py next --ws a",
    "wsl -e oqa status",
  ])("approves %s", command => expect(isOqaCommand(command)).toBe(true));
  it.each([
    "rm -rf /", "ls", "wsl.exe -e rm -rf /", "wsl.exe -e oqa next && rm x", "python3 -c 'print(1)'", "oqa next && rm -rf /", "oqa next; rm x", "oqa next | sh",
    "oqa next > /etc/passwd", "oqa next $(id)", "oqa next `id`", "oqa next\nrm x",
  ])("rejects %s", command => expect(isOqaCommand(command)).toBe(false));
});
