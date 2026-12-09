import { describe, expect, it, vi } from "vitest";
import { parseClaudeUsage, parseResetTime } from "../providers/src/claude/plan-usage.js";
import { parseAntigravityUsage } from "../providers/src/antigravity/plan-usage.js";
import { codexPlanUsage } from "../providers/src/codex/plan-usage.js";
import { copilotPlanUsage } from "../providers/src/copilot/plan-usage.js";
import { ProviderRegistry } from "../providers/src/registry.js";
import { MockAdapter } from "../providers/src/mock.js";

const NOW = Date.parse("2026-12-09T09:00:00Z");

describe("Claude /usage", () => {
  const output = `You are currently using your subscription to power your Claude Code usage

Current session: 14% used · resets Dec 9, 8:10pm (Asia/Ho_Chi_Minh)
Current week (all models): 44% used · resets Dec 11, 9pm (Asia/Ho_Chi_Minh)

What's contributing to your usage?
Last 24h · 398 requests · 13 sessions
  50%  Start fresh when you switch tasks · run /clear`;

  it("reads one window per Current line and ignores the rest", () => {
    expect(parseClaudeUsage(output, NOW)).toEqual({ windows: [
      { id: "session", label: "Session", usedPercent: 14, resetsAt: Date.parse("2026-12-09T13:10:00Z") },
      { id: "week-all-models", label: "Week (all models)", usedPercent: 44, resetsAt: Date.parse("2026-12-11T14:00:00Z") },
    ] });
  });
  it("keeps the reset text when it cannot be turned into a time, and is null when signed out", () => {
    expect(parseClaudeUsage("Current session: 5% used · resets sometime soon", NOW)?.windows[0]).toEqual({ id: "session", label: "Session", usedPercent: 5, resetsAt: null, detail: "resets sometime soon" });
    expect(parseClaudeUsage("Estimated cost: $0.0000\nUsage: 0 input", NOW)).toBeNull();
    expect(parseClaudeUsage(undefined, NOW)).toBeNull();
  });
  it("reads a reset time in the zone it names, in the next year when the date has passed", () => {
    expect(parseResetTime("Jan 2, 12am", "UTC", NOW)).toBe(Date.parse("2027-01-02T00:00:00Z"));
    // New York changes to summer time on 14 March 2027: before it 3:30pm is 20:30 UTC, after it 19:30.
    expect(parseResetTime("Mar 8, 3:30pm", "America/New_York", Date.parse("2027-03-01T00:00:00Z"))).toBe(Date.parse("2027-03-08T20:30:00Z"));
    expect(parseResetTime("Mar 20, 3:30pm", "America/New_York", Date.parse("2027-03-01T00:00:00Z"))).toBe(Date.parse("2027-03-20T19:30:00Z"));
    expect(parseResetTime("Dec 9, 8:10pm", "Not/AZone", NOW)).toBeNull();
    expect(parseResetTime("tomorrow", "UTC", NOW)).toBeNull();
  });
});

describe("Antigravity /usage", () => {
  it("reads the tab-separated table, turning remaining into used and the epoch into no reset time", () => {
    const table = ["Gemini Models\tWeekly Limit Remaining\t52%\t2026-12-14T08:46:45Z", "Gemini Models\tFive Hour Limit Remaining\t92%\t2026-12-09T11:03:17Z",
      "Claude and GPT models\tWeekly Limit Remaining\t41%\t2026-12-14T09:12:32Z", "Claude and GPT models\tFive Hour Limit Remaining\t100%\t1970-01-01T00:00:00Z", ""].join("\n");
    const usage = parseAntigravityUsage(table)!;
    expect(usage.windows.map(w => [w.label, w.usedPercent, w.resetsAt])).toEqual([
      ["Gemini Models · Weekly", 48, Date.parse("2026-12-14T08:46:45Z")], ["Gemini Models · Five Hour", 8, Date.parse("2026-12-09T11:03:17Z")],
      ["Claude and GPT models · Weekly", 59, Date.parse("2026-12-14T09:12:32Z")], ["Claude and GPT models · Five Hour", 0, null]]);
    expect(new Set(usage.windows.map(w => w.id)).size).toBe(4);
  });
  it("is null for anything that is not that table", () => {
    expect(parseAntigravityUsage("Not signed in")).toBeNull();
    expect(parseAntigravityUsage(undefined)).toBeNull();
  });
});

describe("Codex account/rateLimits/read", () => {
  it("names the windows by their length and converts seconds to milliseconds", () => {
    const limits = { limitId: "codex", planType: "plus", primary: { usedPercent: 0, windowDurationMins: 300, resetsAt: 1796819786 }, secondary: { usedPercent: 46, windowDurationMins: 10080, resetsAt: 1796888747 } };
    expect(codexPlanUsage({ rateLimits: limits, rateLimitsByLimitId: { codex: limits } })).toEqual({ plan: "Plus", windows: [
      { id: "codex-primary", label: "5 hours", usedPercent: 0, resetsAt: 1796819786000 }, { id: "codex-secondary", label: "Weekly", usedPercent: 46, resetsAt: 1796888747000 }] });
  });
  it("lists another limit after the main one, named, and is null with no windows", () => {
    const main = { limitId: "codex", primary: { usedPercent: 10, windowDurationMins: 300, resetsAt: 1 } };
    const other = { limitId: "spark", limitName: "Spark", primary: { usedPercent: 70, windowDurationMins: 1440, resetsAt: null } };
    expect(codexPlanUsage({ rateLimits: main, rateLimitsByLimitId: { codex: main, spark: other } })!.windows.map(w => [w.label, w.resetsAt])).toEqual([["5 hours", 1000], ["Spark · 1 days", null]]);
    expect(codexPlanUsage({ rateLimits: null })).toBeNull();
    expect(codexPlanUsage(undefined)).toBeNull();
  });
});

describe("Copilot account.getQuota", () => {
  it("lists only the quotas that have a limit, with the exact figures", () => {
    const quota = { quotaSnapshots: {
      chat: { isUnlimitedEntitlement: true, entitlementRequests: 0, usedRequests: 0, remainingPercentage: 100 },
      premium_interactions: { isUnlimitedEntitlement: false, entitlementRequests: 7100, usedRequests: 5985, remainingPercentage: 15.7, overage: 0, resetDate: "2026-12-09T08:45:06.012Z" } } };
    expect(copilotPlanUsage(quota)).toEqual({ windows: [{ id: "premium_interactions", label: "Premium requests", usedPercent: 100 - 15.7, resetsAt: Date.parse("2026-12-09T08:45:06.012Z"), detail: "5,985 of 7,100 requests" }] });
  });
  it("is null when every quota is unlimited", () => {
    expect(copilotPlanUsage({ quotaSnapshots: { chat: { isUnlimitedEntitlement: true } } })).toBeNull();
    expect(copilotPlanUsage({})).toBeNull();
  });
});

describe("ProviderRegistry.planUsage", () => {
  const usage = { windows: [{ id: "w", label: "W", usedPercent: 1, resetsAt: null }] };
  it("asks the CLI once a minute, shares a run in flight, and does not keep a failure", async () => {
    vi.useFakeTimers();
    try {
      const run = vi.fn<() => Promise<typeof usage>>().mockResolvedValueOnce(usage).mockRejectedValueOnce(new Error("boom")).mockResolvedValue(usage);
      const registry = new ProviderRegistry().register(Object.assign(new MockAdapter({ id: "codex" }), { planUsage: run }));
      expect(await Promise.all([registry.planUsage("codex"), registry.planUsage("codex")])).toEqual([usage, usage]);
      expect(run).toHaveBeenCalledTimes(1);
      vi.advanceTimersByTime(61_000);
      await expect(registry.planUsage("codex")).rejects.toThrow("boom");
      await expect(registry.planUsage("codex")).resolves.toEqual(usage);
      expect(run).toHaveBeenCalledTimes(3);
    } finally { vi.useRealTimers(); }
  });
  it("is null for a provider that reports none", async () => {
    expect(await new ProviderRegistry().register(new MockAdapter({ id: "opencode" })).planUsage("opencode")).toBeNull();
  });
});
