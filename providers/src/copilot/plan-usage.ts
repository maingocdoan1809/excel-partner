import { PlanUsageSchema, type PlanUsage, type PlanUsageWindow } from "../../../protocol/src/usage.js";

interface Quota { isUnlimitedEntitlement?: boolean; entitlementRequests?: number; usedRequests?: number; remainingPercentage?: number; overage?: number; resetDate?: string }
/** `account.getQuota` of the Copilot SDK: snapshots keyed by quota type. */
export interface CopilotQuota { quotaSnapshots?: Record<string, Quota | undefined> }

const LABELS: Record<string, string> = { premium_interactions: "Premium requests", chat: "Chat", completions: "Completions" };

/** Only quotas with a limit are listed; unlimited ones (chat and completions on most plans) say nothing. */
export function copilotPlanUsage(result: CopilotQuota | null | undefined): PlanUsage | null {
  const windows: PlanUsageWindow[] = [];
  for (const [key, quota] of Object.entries(result?.quotaSnapshots ?? {})) {
    if (!quota || quota.isUnlimitedEntitlement || typeof quota.remainingPercentage !== "number" || !(quota.entitlementRequests && quota.entitlementRequests > 0)) continue;
    const reset = quota.resetDate ? Date.parse(quota.resetDate) : NaN;
    const used = quota.usedRequests ?? 0, extra = quota.overage ? ` · ${quota.overage.toLocaleString("en-US")} over` : "";
    windows.push({ id: key, label: LABELS[key] ?? key.replace(/_/g, " ").replace(/^./, letter => letter.toUpperCase()), usedPercent: Math.max(0, Math.min(100, 100 - quota.remainingPercentage)),
      resetsAt: Number.isFinite(reset) ? reset : null, detail: `${used.toLocaleString("en-US")} of ${quota.entitlementRequests.toLocaleString("en-US")} requests${extra}` });
  }
  const parsed = PlanUsageSchema.safeParse({ windows });
  return parsed.success ? parsed.data : null;
}
