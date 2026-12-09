import { PlanUsageSchema, type PlanUsage, type PlanUsageWindow } from "../../../protocol/src/usage.js";

/** The table `agy -p "/usage"` prints, one tab-separated row per limit: group, window, "N%" remaining, reset time (the epoch when nothing is used yet). Null when it has none. */
export function parseAntigravityUsage(text: unknown): PlanUsage | null {
  if (typeof text !== "string") return null;
  const windows: PlanUsageWindow[] = [];
  for (const line of text.split(/\r?\n/)) {
    const [group, window, remaining, reset] = line.split("\t").map(cell => cell.trim());
    const left = /^(\d+(?:\.\d+)?)%$/.exec(remaining ?? "");
    if (!group || !window || !left) continue;
    const name = window.replace(/\s*limit remaining$/i, "");
    const at = Date.parse(reset ?? "");
    windows.push({ id: `${group}-${name}`.toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, ""), label: `${group} · ${name}`,
      usedPercent: Math.max(0, Math.min(100, 100 - Number(left[1]))), resetsAt: Number.isFinite(at) && at > 0 ? at : null });
  }
  const parsed = PlanUsageSchema.safeParse({ windows });
  return parsed.success ? parsed.data : null;
}
