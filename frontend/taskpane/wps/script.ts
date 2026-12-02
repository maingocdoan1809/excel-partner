import type { ExecuteOfficeJsInput } from "../../../protocol/src/index.js";
import { compileCode, jsonResult } from "../executor/office-js.js";

/**
 * `execute_office_js` in WPS: the escape hatch with WPS's own object model in place of Office.js. The code is an async function of the
 * named values; there is no `context` to sync, so each call has happened when it returns. The bridge describes the tool this way to a WPS
 * pane (shared/src/host-overrides.ts), with the same names. Each application says which values it gives the code.
 */
export function scriptTool(parameters: string[], values: () => unknown[]): (input: ExecuteOfficeJsInput) => Promise<unknown> {
  return async (input) => {
    const run = compileCode(parameters, input.code);
    const returned = await run(...values());
    return { result: returned === undefined ? null : jsonResult(returned) };
  };
}
