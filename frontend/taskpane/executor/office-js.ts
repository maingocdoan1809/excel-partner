import type { ExecuteOfficeJsInput, HostId } from "../../../protocol/src/index.js";
import { ToolFailure } from "./common.js";
import { backgroundExcel } from "./background-excel.js";
import { bulkHelpers } from "./bulk.js";

/** Largest JSON result (characters) sent back to the model. */
const MAX_RESULT_CHARS = 30_000;

const AsyncFunction = Object.getPrototypeOf(async function () {
  /* constructor access only */
}).constructor as new (...args: string[]) => (...values: unknown[]) => Promise<unknown>;

type SyncContext = { sync(): Promise<void> };

/** The model's code as an async function of the named values; code that does not compile is reported as bad arguments. */
export function compileCode(parameters: string[], code: string): (...values: unknown[]) => Promise<unknown> {
  try {
    return new AsyncFunction(...parameters, code);
  } catch (error) {
    throw new ToolFailure("invalid_arguments", `the code does not compile: ${error instanceof Error ? error.message : String(error)}`);
  }
}

/** What the code returned, checked to be plain JSON and small enough to send back to the model. */
export function jsonResult(returned: unknown): unknown {
  let json: string;
  try {
    json = JSON.stringify(returned);
  } catch {
    throw new ToolFailure("invalid_arguments", "the returned value is not JSON-serialisable; return plain objects, numbers or strings");
  }
  if (json.length > MAX_RESULT_CHARS) {
    throw new ToolFailure("size_limit_exceeded", `the result is ${json.length} characters (limit ${MAX_RESULT_CHARS}); return less data`);
  }
  return JSON.parse(json) as unknown;
}

function hostRunner(host: HostId): (batch: (context: SyncContext) => Promise<unknown>) => Promise<unknown> {
  const available = host === "word" ? typeof Word !== "undefined" : host === "powerpoint" ? typeof PowerPoint !== "undefined" : typeof Excel !== "undefined";
  if (!available) throw new ToolFailure("unsupported", `${namespaceOf(host)} is not available in this task pane`);
  if (host === "word") return (batch) => Word.run(batch as never);
  if (host === "powerpoint") return (batch) => PowerPoint.run(batch as never);
  // Plain Excel.run: the model's code may already have changed things, so it is never run a second time.
  return (batch) => Excel.run(batch as never);
}

function namespaceOf(host: HostId): string {
  return host === "word" ? "Word" : host === "powerpoint" ? "PowerPoint" : "Excel";
}

function hostNamespace(host: HostId): unknown {
  return host === "word" ? Word : host === "powerpoint" ? PowerPoint : Excel;
}

/**
 * Office.js escape hatch, enabled by default. BRIDGE_ALLOW_OFFICE_JS=0 disables
 * forwarding and MCP discovery. The code runs with the
 * task pane's Office access and can change or delete anything in the workbook.
 */
export async function executeOfficeJs(input: ExecuteOfficeJsInput, host: HostId = "excel"): Promise<unknown> {
  // The code sees `context`, the host's namespace under its own name (Excel, Word or PowerPoint) and `Office`.
  const namespace = host === "word" ? "Word" : host === "powerpoint" ? "PowerPoint" : "Excel";
  const fn = compileCode(["context", namespace, "Office", "partner"], input.code);

  const runner = hostRunner(host);
  const background = host === "excel" ? backgroundExcel() : null;
  return runner(async (context) => {
    const returned = await fn(background?.wrap(context) ?? context, background?.namespace ?? hostNamespace(host), background?.wrap(Office) ?? Office, bulkHelpers);
    await context.sync();
    const navigation = background?.skipped.size ? {
      navigationSuppressed: [...background.skipped],
      note: "Updated in the background without moving the user's selection or freezing the screen. Use explicit sheet/range references; return cell links for the user to navigate.",
    } : {};
    if (returned === undefined) return { result: null, ...navigation };
    return { result: jsonResult(returned), ...navigation };
  });
}
