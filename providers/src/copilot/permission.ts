/** Built-in Copilot tools the skills need next to the workbook tools: start, message, read and list sub-agents, and the shell. */
export const AGENT_BUILTIN_TOOLS = ["task", "write_agent", "read_agent", "list_agents", "bash", "powershell"] as const;

type Decision = { kind: "approve-once" } | { kind: "reject"; feedback: string };

/**
 * What the Copilot CLI may do: web pages when web search is on, and everything else (its shell, for one) only as far as the person
 * allows it in the pane, which is the same Ask/Auto flow as for every other provider. A refusal carries its reason: without one the
 * CLI treats it as the person saying no and ends the turn; with one the model reads the reason and carries on.
 */
export async function copilotPermission(request: object & { kind: string }, webSearch: boolean, authorize?: (args: unknown) => Promise<boolean>): Promise<Decision> {
  if (webSearch && request.kind === "url") return { kind: "approve-once" };
  let approved = false;
  try { approved = await authorize?.(request) ?? false; } catch { /* fail closed */ }
  return approved ? { kind: "approve-once" } : { kind: "reject", feedback: `The user did not allow this ${request.kind} request. Do not repeat it; use the other tools, or tell the user what you could not do.` };
}
