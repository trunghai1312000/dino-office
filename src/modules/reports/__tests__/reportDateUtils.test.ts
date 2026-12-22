import { describe, expect, it } from "vitest";
import {
  applyWeekendShift,
  buildReportsOverviewFromSnapshot,
  computeOccurrenceStatus,
  computeReportStats,
  generateRuleOccurrences,
  partitionTimelineOccurrences,
} from "@/modules/reports/reportDateUtils";
import {
  createEmptyReportsAdapter,
  type ReportOccurrence,
  type ReportRule,
} from "@/modules/reports/types";

describe("reports types, recurrence engine, timeline & stats", () => {
  const today = new Date(2026, 11, 21); // 2026-12-21 (Monday)

  const makeOcc = (overrides: Partial<ReportOccurrence>): ReportOccurrence => ({
    id: "occ-1",
    ruleId: "rule-1",
    periodLabel: "Kỳ 12/2026",
    due_date: "2026-12-21",
    completed_at: null,
    snoozed_until: null,
    createdAt: "2026-12-01T00:00:00.000Z",
    updatedAt: "2026-12-01T00:00:00.000Z",
    ...overrides,
  });

  const makeWeeklyRule = (overrides: Partial<ReportRule> = {}): ReportRule => ({
    id: "rule-w",
    title: "Báo cáo tuần",
    categoryId: "cat-1",
    recipient: "Văn phòng",
    priority: "normal",
    notes: "",
    status: "active",
    recurrence: {
      type: "weekly",
      dayOfWeek: 5, // Friday
      startDate: "2026-12-01",
      endDate: "2026-12-31",
      weekendShift: "none",
    },
    remind_days: [1, 0],
    remind_time: "08:30",
    attachments: [],
    createdAt: "2026-12-01T00:00:00.000Z",
    updatedAt: "2026-12-01T00:00:00.000Z",
    ...overrides,
  });

  it("derives overdue, due_soon (0..7 days), upcoming, snoozed, and completed strictly from dates", () => {
    expect(computeOccurrenceStatus(makeOcc({ due_date: "2026-12-20" }), today)).toBe("overdue");
    expect(computeOccurrenceStatus(makeOcc({ due_date: "2026-12-21" }), today)).toBe("due_soon");
    expect(computeOccurrenceStatus(makeOcc({ due_date: "2026-12-28" }), today)).toBe("due_soon");
    expect(computeOccurrenceStatus(makeOcc({ due_date: "2026-12-29" }), today)).toBe("upcoming");
    expect(
      computeOccurrenceStatus(
        makeOcc({ due_date: "2026-12-20", snoozed_until: "2026-12-22" }),
        today
      )
    ).toBe("snoozed");
    expect(
      computeOccurrenceStatus(
        makeOcc({ due_date: "2026-12-10", completed_at: "2026-12-09T10:00:00.000Z" }),
        today
      )
    ).toBe("completed");
  });

  it("shifts weekend due dates according to weekendShift policy", () => {
    expect(applyWeekendShift("2026-12-26", "none")).toBe("2026-12-26");
    expect(applyWeekendShift("2026-12-26", "prev_friday")).toBe("2026-12-25");
    expect(applyWeekendShift("2026-12-26", "next_monday")).toBe("2026-12-28");
    expect(applyWeekendShift("2026-12-27", "prev_friday")).toBe("2026-12-25");
    expect(applyWeekendShift("2026-12-27", "next_monday")).toBe("2026-12-28");
  });

  it("generates all recurring weekly and monthly occurrences across range", () => {
    const weekly = generateRuleOccurrences(makeWeeklyRule());
    expect(weekly.map((o) => o.due_date)).toEqual([
      "2026-12-04",
      "2026-12-11",
      "2026-12-18",
      "2026-12-25",
    ]);

    const monthly = generateRuleOccurrences({
      ...makeWeeklyRule({ id: "rule-m", title: "Báo cáo tháng" }),
      recurrence: {
        type: "monthly",
        dueDayOfMonth: 26,
        startDate: "2026-12-01",
        endDate: "2027-02-28",
        weekendShift: "prev_friday",
      },
    });
    expect(monthly.map((o) => o.due_date)).toEqual([
      "2026-12-25", // Sat 26 -> Fri 25
      "2027-01-26", // Tue
      "2027-02-26", // Fri
    ]);
  });

  it("starts empty with zero fake data", async () => {
    const adapter = createEmptyReportsAdapter();
    const snap = await adapter.loadSnapshot();
    expect(snap.categories).toEqual([]);
    expect(snap.rules).toEqual([]);
    expect(snap.occurrences).toEqual([]);
    const overview = buildReportsOverviewFromSnapshot(snap, today);
    expect(overview.overdueCount).toBe(0);
    expect(overview.dueSoonCount).toBe(0);
    expect(overview.upcomingItems).toEqual([]);
  });

  it("completes only the selected weekly occurrence, deletes rules cleanly, and keeps completed history immutable on edit", async () => {
    const adapter = createEmptyReportsAdapter();
    const cat = await adapter.saveCategory({ name: "Báo cáo tuần", color: "#2563eb" });
    const created = await adapter.saveRule({
      title: "Báo cáo giao ban",
      categoryId: cat.id,
      recipient: "Văn phòng",
      priority: "normal",
      notes: "",
      recurrence: {
        type: "weekly",
        dayOfWeek: 5,
        startDate: "2026-12-01",
        endDate: "2026-12-31",
        weekendShift: "none",
      },
      remind_days: [1, 0],
      remind_time: "08:30",
      attachments: [],
    });

    expect(created.occurrences.length).toBe(4);
    const firstOcc = created.occurrences[0];
    const afterComplete = await adapter.markOccurrenceCompleted(firstOcc.id, true);
    expect(afterComplete.occurrences.filter((o) => o.completed_at !== null).length).toBe(1);
    expect(afterComplete.occurrences.filter((o) => o.completed_at === null).length).toBe(3);

    const rule = created.rules[0];
    const afterEdit = await adapter.saveRule({
      id: rule.id,
      title: "Báo cáo giao ban MỚI",
      categoryId: cat.id,
      recipient: "Ban Giám đốc",
      priority: "high",
      notes: "",
      recurrence: rule.recurrence,
      remind_days: [2, 0],
      remind_time: "09:00",
      attachments: [],
    });

    const preserved = afterEdit.occurrences.find((o) => o.id === firstOcc.id);
    expect(preserved?.ruleSnapshot?.title).toBe("Báo cáo giao ban");
    expect(preserved?.completed_at).not.toBeNull();

    const afterDelete = await adapter.deleteRule(rule.id);
    expect(afterDelete.rules.length).toBe(0);
    expect(afterDelete.occurrences.length).toBe(0);
  });

  it("partitions timeline into 4 mutually exclusive buckets and computes stats accurately", () => {
    const rule = makeWeeklyRule();
    const cats = [{ id: "cat-1", name: "Hành chính", color: "#2563eb", createdAt: "" }];
    const occs: ReportOccurrence[] = [
      makeOcc({ id: "o-past", due_date: "2026-12-19" }), // overdue
      makeOcc({ id: "o-soon", due_date: "2026-12-25" }), // next_7_days
      makeOcc({ id: "o-month", due_date: "2026-12-30" }), // this_month
      makeOcc({ id: "o-later", due_date: "2027-01-10" }), // later
      makeOcc({ id: "o-done", due_date: "2026-12-10", completed_at: "2026-12-09T09:00:00Z" }),
    ];

    const buckets = partitionTimelineOccurrences(occs, [rule], cats, today);
    expect(buckets.overdue.map((e) => e.occ.id)).toEqual(["o-past"]);
    expect(buckets.next_7_days.map((e) => e.occ.id)).toEqual(["o-soon"]);
    expect(buckets.this_month.map((e) => e.occ.id)).toEqual(["o-month"]);
    expect(buckets.later.map((e) => e.occ.id)).toEqual(["o-later"]);

    const stats = computeReportStats(
      { categories: cats, rules: [rule], occurrences: occs },
      "month",
      today
    );
    expect(stats.activeRulesCount).toBe(1);
    expect(stats.totalOccurrences).toBe(4); // excludes 2027-01-10
    expect(stats.completedCount).toBe(1);
    expect(stats.onTimeRate).toBe(100);
    expect(stats.urgentCount).toBe(2);
    expect(stats.lateRules.length).toBe(1);
  });
});
