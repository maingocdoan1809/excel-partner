import { z } from "zod";

/** Input includes cached tokens; cachedInputTokens is a subset, not added again. */
export const TokenUsageSchema = z.object({
  inputTokens: z.number().int().nonnegative(),
  outputTokens: z.number().int().nonnegative(),
  cachedInputTokens: z.number().int().nonnegative(),
  totalTokens: z.number().int().nonnegative(),
  /** Optional cache split. Both cache buckets are already included in inputTokens. */
  cacheWriteTokens: z.number().int().nonnegative().optional(),
  uncachedInputTokens: z.number().int().nonnegative().optional(),
  /** Original integer from Copilot session.usage_record; 1 credit = 1e9 nano AI units. */
  copilotCreditNanoAiu: z.number().int().nonnegative().safe().optional(),
  source: z.enum(["copilot_events", "copilot_acp", "claude_result", "codex_thread", "opencode_export"]).optional(),
  /** Subset of outputTokens after provider-specific normalisation. */
  reasoningTokens: z.number().int().nonnegative().optional(),
  providerSessionId: z.string().optional(),
  /** Legacy records can contain rounded /usage credits. New records retain nano units. */
  copilotCredits: z.number().nonnegative().optional(),
});
export type TokenUsage = z.infer<typeof TokenUsageSchema>;

/**
 * What the tools cost one turn, by tool name: calls made, calls that failed, and characters of result handed back to the
 * model. Names and sizes only, never arguments or contents.
 */
export const ToolStatsSchema = z.record(z.object({
  calls: z.number().int().nonnegative(),
  errors: z.number().int().nonnegative(),
  resultChars: z.number().int().nonnegative(),
}));
export type ToolStats = z.infer<typeof ToolStatsSchema>;

/** Characters a tool result adds to the model's context. A picture counts for its text only: its bytes are not text tokens. */
export function toolResultChars(result: { ok: boolean; data?: unknown; error?: unknown }): number {
  const body = result.ok ? result.data : result.error;
  if (body && typeof body === "object" && "image" in body) {
    const { image: _image, ...rest } = body as Record<string, unknown>;
    return JSON.stringify(rest).length;
  }
  return JSON.stringify(body ?? null).length;
}

/** Provider namespace prevents two CLIs with the same native ID sharing accounting. */
export function providerSessionKey(provider: string, nativeId: string): string { return `${provider}:${nativeId}`; }

export interface UsageSummary extends TokenUsage {
  sessionId: string;
  provider?: string;
  title?: string;
  turns: number;
  reportedTurns: number;
  creditReportedTurns: number;
  exactCreditReportedTurns?: number;
  cacheSplitReportedTurns?: number;
  originalReportedTurns?: number;
  reasoningReportedTurns?: number;
  providerSessionIds?: string[];
  durationMs: number;
  startedAt: number;
  updatedAt: number;
}

/** One limit of a provider's plan (the 5-hour window, the weekly one, a request allowance), as the provider's CLI reports it. */
export const PlanUsageWindowSchema = z.object({
  id: z.string().min(1).max(80),
  label: z.string().min(1).max(120),
  /** How much of the allowance is used, 0 to 100. */
  usedPercent: z.number().min(0).max(100),
  /** When the allowance renews, in epoch milliseconds; null when the CLI does not say. */
  resetsAt: z.number().int().nonnegative().nullable(),
  /** Exact figures when the CLI gives them, for example "5,985 of 7,100 requests". */
  detail: z.string().max(200).optional(),
});
export const PlanUsageSchema = z.object({
  plan: z.string().max(80).optional(),
  windows: z.array(PlanUsageWindowSchema).min(1).max(12),
});
export type PlanUsageWindow = z.infer<typeof PlanUsageWindowSchema>;
export type PlanUsage = z.infer<typeof PlanUsageSchema>;
