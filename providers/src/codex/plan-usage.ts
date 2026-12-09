import { PlanUsageSchema, type PlanUsage, type PlanUsageWindow } from "../../../protocol/src/usage.js";

interface RateWindow { usedPercent?: number; windowDurationMins?: number | null; resetsAt?: number | null }
interface RateLimits { limitId?: string | null; limitName?: string | null; planType?: string | null; primary?: RateWindow | null; secondary?: RateWindow | null }
/** `account/rateLimits/read` of the Codex app-server. */
export interface CodexRateLimits { rateLimits?: RateLimits | null; rateLimitsByLimitId?: Record<string, RateLimits | null> | null }

function windowName(minutes: number | null | undefined): string {
  if (!minutes) return "Limit";
  if (minutes % 10_080 === 0) return minutes === 10_080 ? "Weekly" : `${minutes / 10_080} weeks`;
  if (minutes % 1_440 === 0) return `${minutes / 1_440} days`;
  if (minutes % 60 === 0) return `${minutes / 60} hours`;
  return `${minutes} minutes`;
}

/** The plan's limit windows; further limits (a model's own) come after the main one, named by their label. */
export function codexPlanUsage(result: CodexRateLimits | null | undefined): PlanUsage | null {
  const main = result?.rateLimits;
  const sets = [main, ...Object.values(result?.rateLimitsByLimitId ?? {}).filter(item => item && item.limitId !== main?.limitId)];
  const windows: PlanUsageWindow[] = [];
  for (const set of sets) {
    if (!set) continue;
    const prefix = set === main ? "" : `${set.limitName ?? set.limitId ?? "Other"} · `;
    for (const [key, item] of [["primary", set.primary], ["secondary", set.secondary]] as const) {
      if (!item || typeof item.usedPercent !== "number") continue;
      windows.push({ id: `${set.limitId ?? "codex"}-${key}`, label: `${prefix}${windowName(item.windowDurationMins)}`, usedPercent: Math.max(0, Math.min(100, item.usedPercent)),
        resetsAt: typeof item.resetsAt === "number" && item.resetsAt > 0 ? item.resetsAt * 1000 : null });
    }
  }
  const plan = main?.planType ? main.planType.replace(/^./, letter => letter.toUpperCase()) : undefined;
  const parsed = PlanUsageSchema.safeParse({ ...(plan ? { plan } : {}), windows });
  return parsed.success ? parsed.data : null;
}
