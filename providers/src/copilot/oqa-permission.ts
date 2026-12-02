/** Built-in Copilot tools the odoo-test skill needs next to the workbook tools: start, message, read and list sub-agents, and the shell (bash, powershell) for `oqa`. */
export const AGENT_BUILTIN_TOOLS = ["task", "write_agent", "read_agent", "list_agents", "bash", "powershell"] as const;

const OQA = /^\s*(?:wsl(?:\.exe)?\s+(?:(?:-e|--exec|--)\s+)?)?(?:"[^"]*(?:python|py)[^"]*"\s+|'[^']*(?:python|py)[^']*'\s+|[^\s;&|<>`$"']*(?:python[\d.]*|py)(?:\.exe)?\s+)?(?:"[^"]*oqa\.py"|'[^']*oqa\.py'|[^\s;&|<>`$]*oqa(?:\.py|\.exe|\.cmd)?)(?:\s|$)/i;
const CHAINING = /[;&|<>`]|\$\(|\r|\n/;

/** True for one plain `oqa ...` call (also `python .../oqa.py ...`, and the same through `wsl -e`): no chaining, redirection or substitution, so nothing else rides along. */
export function isOqaCommand(text: string): boolean {
  return OQA.test(text) && !CHAINING.test(text);
}
