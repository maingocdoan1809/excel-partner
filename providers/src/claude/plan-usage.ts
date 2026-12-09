import { PlanUsageSchema, type PlanUsage, type PlanUsageWindow } from "../../../protocol/src/usage.js";

const MONTHS = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];

/** Milliseconds the zone is ahead of UTC at that instant. */
function zoneOffsetMs(at: number, zone: string): number {
  const parts = Object.fromEntries(new Intl.DateTimeFormat("en-US", { timeZone: zone, hourCycle: "h23", year: "numeric", month: "numeric", day: "numeric", hour: "numeric", minute: "numeric", second: "numeric" })
    .formatToParts(new Date(at)).map(part => [part.type, Number(part.value)]));
  return Date.UTC(parts.year!, parts.month! - 1, parts.day!, parts.hour!, parts.minute!, parts.second!) - Math.floor(at / 1000) * 1000;
}

/** "Dec 9, 8:10pm" (or "Dec 11, 9pm") read as local time in an IANA zone. The CLI prints no year: it is the first one that is not already past. */
export function parseResetTime(text: string, zone: string, now = Date.now()): number | null {
  const match = /^([A-Za-z]{3})[a-z]*\.?\s+(\d{1,2}),?\s+(\d{1,2})(?::(\d{2}))?\s*(am|pm)$/i.exec(text.trim());
  const month = match ? MONTHS.indexOf(match[1]!.toLowerCase()) : -1;
  if (!match || month < 0) return null;
  const hour = Number(match[3]) % 12 + (match[5]!.toLowerCase() === "pm" ? 12 : 0), minute = Number(match[4] ?? 0), day = Number(match[2]);
  try {
    const year = new Date(now).getUTCFullYear();
    for (const candidate of [year, year + 1]) {
      const wall = Date.UTC(candidate, month, day, hour, minute);
      const first = wall - zoneOffsetMs(wall, zone);
      const at = wall - zoneOffsetMs(first, zone);
      if (at >= now - 36 * 3_600_000) return at;
    }
  } catch { /* an unknown zone name */ }
  return null;
}

/** The text `claude -p "/usage"` prints: one `Current <window>: N% used · resets <time> (<zone>)` line per limit. Null when it has none (signed out, or an API key). */
export function parseClaudeUsage(text: unknown, now = Date.now()): PlanUsage | null {
  if (typeof text !== "string") return null;
  const windows: PlanUsageWindow[] = [];
  for (const line of text.split(/\r?\n/)) {
    const match = /^Current ([^:]+):\s*(\d+(?:\.\d+)?)%\s+used(?:\s*·\s*resets\s+(.+?))?\s*$/.exec(line.trim());
    if (!match) continue;
    const label = match[1]!.replace(/^./, letter => letter.toUpperCase());
    const reset = match[3] ? /^(.*?)\s*\(([^)]+)\)$/.exec(match[3]) : null;
    const resetsAt = reset ? parseResetTime(reset[1]!, reset[2]!, now) : null;
    windows.push({ id: label.toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, ""), label, usedPercent: Math.min(100, Number(match[2])), resetsAt,
      ...(match[3] && resetsAt === null ? { detail: `resets ${match[3]}` } : {}) });
  }
  const parsed = PlanUsageSchema.safeParse({ windows });
  return parsed.success ? parsed.data : null;
}
