import type { z } from "zod";
import { CONNECTED_READ_TOOLS_BY_HOST, type CreateArtifactInput, type HostId, type ToolResult } from "../../../protocol/src/index.js";
import { ToolFailure, toToolError } from "../executor/common.js";
import type { HostAdapter } from "../host/types.js";
import { wpsPaneDocument } from "./api.js";

/** Runs one tool. The signal is the request's: a tool that waits for the person (a review card) stops when the request does. */
export type Handler = (args: never, signal?: AbortSignal) => Promise<unknown>;

/** The files the bridge hands a pane that opens files by path (see bridge/src/office-runtime.ts, `handOverFiles`): not part of any tool's schema. */
const FILE_KEYS = ["imagePath", "filePath", "exportPath"] as const;

/** What the three WPS applications have in common: the tool that shows a preview card in the pane only acknowledges the call. */
export const SHARED_TOOLS: Record<string, Handler> = {
  create_artifact: (async (input: CreateArtifactInput) => ({ filename: input.filename, characters: input.content.length, shown: true })) as Handler,
};

/** What WPS throws is a plain Error: say it was WPS that refused. */
function toolError(error: unknown) {
  return toToolError(error instanceof ToolFailure ? error : new ToolFailure("office_error", error instanceof Error ? error.message : String(error)));
}

/**
 * The `execute` of a WPS host: look the tool up by name and run it. The names and arguments are the Office tools': the model sees one
 * catalog. With `schemas` the arguments are parsed again, which fills the defaults the bridge's validation leaves out.
 */
export function wpsToolRunner(tools: Record<string, Handler>, schemas?: Record<string, z.ZodTypeAny>, host?: HostId): HostAdapter["execute"] {
  const backgroundReads = new Set<string>(host ? CONNECTED_READ_TOOLS_BY_HOST[host] : []);
  return async (tool, args, signal): Promise<ToolResult> => {
    const handler = tools[tool];
    if (!handler) return { ok: false, error: { code: "unknown_tool", message: `unknown tool '${tool}'` } };
    try {
      // Selection and window-based operations use the active WPS tab. Cross-file reads use the pane's own document.
      if (host && !backgroundReads.has(tool) && !wpsPaneDocument.isActive(host)) {
        throw new ToolFailure("office_error", "Activate this file in WPS before running this action.");
      }
      let input = args;
      const schema = schemas?.[tool];
      if (schema) {
        // A tool's schema is strict, so the bridge's file paths are set aside while the arguments are parsed and put back after.
        const given = (args ?? {}) as Record<string, unknown>;
        const files = Object.fromEntries(FILE_KEYS.filter((key) => key in given).map((key) => [key, given[key]]));
        const rest = Object.fromEntries(Object.entries(given).filter(([key]) => !(FILE_KEYS as readonly string[]).includes(key)));
        const parsed = schema.safeParse(rest);
        if (!parsed.success) {
          const message = parsed.error.issues.map((issue) => `${issue.path.join(".") || "arguments"}: ${issue.message}`).join("; ");
          throw new ToolFailure("invalid_arguments", message);
        }
        input = { ...(parsed.data as object), ...files };
      }
      return { ok: true, data: await handler(input as never, signal) };
    } catch (error) {
      return { ok: false, error: toolError(error) };
    }
  };
}
