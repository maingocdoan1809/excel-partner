// @vitest-environment jsdom
import { describe, expect, it, vi } from "vitest";
import { formatReset, renderPlanUsage, setupPlanUsage } from "../frontend/taskpane/ui/plan-usage.js";

const NOW = Date.parse("2026-12-09T09:00:00Z");
const minutes = (count: number) => NOW + count * 60_000;

describe("formatReset", () => {
  it("counts down in the largest sensible unit", () => {
    expect(formatReset(NOW - 1, NOW)).toBe("Resets now");
    expect(formatReset(minutes(45), NOW)).toBe("Resets in 45m");
    expect(formatReset(minutes(192), NOW)).toBe("Resets in 3h 12m");
    expect(formatReset(minutes(60 * 24 * 4 + 120), NOW)).toBe("Resets in 4d 2h");
    expect(formatReset(minutes(60 * 24 * 20), NOW)).toMatch(/^Resets \D+\s?\d+|^Resets \d+/);
  });
});

describe("renderPlanUsage", () => {
  it("writes each limit's figure, a bar with the same value, and its reset and detail", () => {
    const box = document.createElement("div");
    renderPlanUsage(box, { plan: "Plus", windows: [
      { id: "a", label: "5 hours", usedPercent: 12.4, resetsAt: minutes(90) },
      { id: "b", label: "Premium requests", usedPercent: 84.3, resetsAt: null, detail: "5,985 of 7,100 requests" },
      { id: "c", label: "Weekly", usedPercent: 99.6, resetsAt: null }] }, NOW);
    expect(box.querySelector(".usage-plan-name")?.textContent).toBe("Plus plan");
    const rows = [...box.querySelectorAll<HTMLElement>(".usage-window")];
    expect(rows.map(row => row.querySelector(".usage-window-percent")?.textContent)).toEqual(["12% used", "84% used", "100% used"]);
    expect(rows.map(row => row.dataset.level)).toEqual(["ok", "warn", "high"]);
    expect(rows[0]!.querySelector(".usage-bar")?.getAttribute("aria-valuenow")).toBe("12");
    expect(rows[0]!.querySelector<HTMLElement>(".usage-bar > span")?.style.width).toBe("12.4%");
    expect(rows[0]!.querySelector(".usage-window-note")?.textContent).toBe("Resets in 1h 30m");
    expect(rows[1]!.querySelector(".usage-window-note")?.textContent).toBe("5,985 of 7,100 requests");
    expect(rows[2]!.querySelector(".usage-window-note")).toBeNull();
  });
});

describe("setupPlanUsage", () => {
  const setup = (over: Partial<Parameters<typeof setupPlanUsage>[0]> = {}) => {
    const container = document.createElement("div");
    const planUsage = vi.fn(async () => ({ windows: [{ id: "a", label: "5 hours", usedPercent: 10, resetsAt: null }] }));
    const deps = { getClient: () => ({ connected: true, planUsage }) as never, getProvider: () => "codex" as const, supported: () => true, container, ...over };
    return { container, planUsage, panel: setupPlanUsage(deps) };
  };
  it("loads and shows the limits of the current provider", async () => {
    const { container, planUsage, panel } = setup();
    const shown = panel.show();
    expect(container.textContent).toBe("Loading plan limits…");
    await shown;
    expect(planUsage).toHaveBeenCalledWith("codex");
    expect(container.querySelector(".usage-window-label")?.textContent).toBe("5 hours");
  });
  it("says so when the provider reports none, is signed out, offline, or fails", async () => {
    const unsupported = setup({ supported: () => false });
    await unsupported.panel.show();
    expect(unsupported.container.textContent).toContain("does not report plan limits");
    expect(unsupported.planUsage).not.toHaveBeenCalled();
    const empty = setup({ getClient: () => ({ connected: true, planUsage: async () => null }) as never });
    await empty.panel.show();
    expect(empty.container.textContent).toContain("No plan limits reported");
    const offline = setup({ getClient: () => ({ connected: false }) as never });
    await offline.panel.show();
    expect(offline.container.textContent).toBe("Not connected to the bridge.");
    const failing = setup({ getClient: () => ({ connected: true, planUsage: async () => { throw new Error("x"); } }) as never });
    await failing.panel.show();
    expect(failing.container.textContent).toBe("Could not read the plan limits.");
  });
  it("shows only the newest request when the popover is reopened while one is running", async () => {
    let release!: (value: unknown) => void;
    const slow = new Promise(resolve => { release = resolve; });
    let calls = 0;
    const { container, panel } = setup({ getClient: () => ({ connected: true, planUsage: () => (++calls === 1 ? slow : Promise.resolve({ windows: [{ id: "n", label: "New", usedPercent: 1, resetsAt: null }] })) }) as never });
    const first = panel.show();
    await panel.show();
    release({ windows: [{ id: "o", label: "Old", usedPercent: 1, resetsAt: null }] });
    await first;
    expect(container.querySelector(".usage-window-label")?.textContent).toBe("New");
  });
});
