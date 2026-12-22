import { convertSolarToLunar } from "@/utils/vietnameseCalendar";
import type { ReportsOverviewState, UpcomingReportPreviewItem } from "@/types";
import type {
  ComputedOccurrenceStatus,
  ReportCategory,
  ReportOccurrence,
  ReportPriority,
  ReportRecurrenceType,
  ReportRule,
  ReportsSnapshot,
  WeekendShiftPolicy,
} from "@/modules/reports/types";

const MS_PER_DAY = 86_400_000;

export const RECURRENCE_LABELS: Record<ReportRecurrenceType, string> = {
  weekly: "Hàng tuần",
  biweekly: "2 tuần một lần",
  monthly: "Hàng tháng",
  quarterly: "Hàng quý",
  semiannual: "6 tháng một lần",
  yearly: "Hàng năm",
  custom: "Tùy chỉnh",
};

export const WEEKEND_SHIFT_LABELS: Record<WeekendShiftPolicy, string> = {
  none: "Giữ nguyên ngày",
  prev_friday: "Dời về thứ Sáu trước",
  next_monday: "Dời sang thứ Hai sau",
};

export const PRIORITY_LABELS: Record<ReportPriority, string> = {
  low: "Thấp",
  normal: "Bình thường",
  high: "Cao",
  urgent: "Khẩn",
};

export const WEEKDAY_NAMES_VI = [
  "Chủ Nhật",
  "Thứ Hai",
  "Thứ Ba",
  "Thứ Tư",
  "Thứ Năm",
  "Thứ Sáu",
  "Thứ Bảy",
] as const;

export function toIsoDate(date: Date): string {
  const y = date.getFullYear();
  const m = String(date.getMonth() + 1).padStart(2, "0");
  const d = String(date.getDate()).padStart(2, "0");
  return `${y}-${m}-${d}`;
}

export function parseIsoDate(iso: string): Date {
  const [y, m, d] = iso.split("-").map((v) => Number.parseInt(v, 10));
  return new Date(y || 1970, (m || 1) - 1, d || 1);
}

function startOfDayLocal(date: Date): Date {
  return new Date(date.getFullYear(), date.getMonth(), date.getDate());
}

/**
 * Positive => days remaining until target; 0 => today; negative => overdue days.
 */
export function diffCalendarDays(targetIso: string, today = new Date()): number {
  const target = startOfDayLocal(parseIsoDate(targetIso));
  const base = startOfDayLocal(today);
  return Math.round((target.getTime() - base.getTime()) / MS_PER_DAY);
}

export function getIsoWeekNumber(date: Date): number {
  const d = new Date(Date.UTC(date.getFullYear(), date.getMonth(), date.getDate()));
  const dayNum = d.getUTCDay() || 7;
  d.setUTCDate(d.getUTCDate() + 4 - dayNum);
  const yearStart = new Date(Date.UTC(d.getUTCFullYear(), 0, 1));
  return Math.ceil(((d.getTime() - yearStart.getTime()) / MS_PER_DAY + 1) / 7);
}

/**
 * Status is always derived from dates at runtime — never hard-coded in storage.
 * - completed: completed_at is non-null
 * - snoozed: snoozed_until is today or in the future
 * - overdue: daysDelta < 0
 * - due_soon: 0 <= daysDelta <= 7
 * - upcoming: daysDelta > 7
 */
export function computeOccurrenceStatus(
  occ: ReportOccurrence,
  today = new Date()
): ComputedOccurrenceStatus {
  if (occ.completed_at !== null) return "completed";
  if (occ.snoozed_until) {
    const snoozeDelta = diffCalendarDays(occ.snoozed_until, today);
    if (snoozeDelta >= 0) return "snoozed";
  }
  const delta = diffCalendarDays(occ.due_date, today);
  if (delta < 0) return "overdue";
  if (delta <= 7) return "due_soon";
  return "upcoming";
}

export function applyWeekendShift(
  isoDate: string,
  policy: WeekendShiftPolicy
): string {
  if (policy === "none") return isoDate;
  const date = parseIsoDate(isoDate);
  const dow = date.getDay(); // 0 = Sun, 6 = Sat
  if (dow !== 0 && dow !== 6) return isoDate;

  const adjusted = new Date(date);
  if (policy === "prev_friday") {
    adjusted.setDate(date.getDate() - (dow === 6 ? 1 : 2));
  } else {
    adjusted.setDate(date.getDate() + (dow === 6 ? 2 : 1));
  }
  return toIsoDate(adjusted);
}

function lastDayOfMonth(year: number, monthIndex: number): number {
  return new Date(year, monthIndex + 1, 0).getDate();
}

function buildOccurrence(
  rule: ReportRule,
  dueDateIso: string,
  periodLabel: string,
  seq: number,
  nowIso: string
): ReportOccurrence {
  return {
    id: `occ-${rule.id}-${dueDateIso}-${seq}`,
    ruleId: rule.id,
    periodLabel,
    due_date: dueDateIso,
    completed_at: null,
    snoozed_until: null,
    ruleSnapshot: {
      title: rule.title,
      categoryId: rule.categoryId,
      recipient: rule.recipient,
    },
    createdAt: nowIso,
    updatedAt: nowIso,
  };
}

/**
 * Generates recurring occurrences for a rule across the horizon (default 12 months, capped at 60).
 * Paused/archived rules return an empty list of open occurrences.
 */
export function generateRuleOccurrences(
  rule: ReportRule,
  options?: { horizonMonths?: number; maxCount?: number; nowIso?: string }
): ReportOccurrence[] {
  if (rule.status !== "active") return [];

  const horizonMonths = options?.horizonMonths ?? 12;
  const maxCount = options?.maxCount ?? 60;
  const nowIso = options?.nowIso ?? new Date().toISOString();

  const rec = rule.recurrence;
  const start = startOfDayLocal(parseIsoDate(rec.startDate));
  const horizonEnd = new Date(
    start.getFullYear(),
    start.getMonth() + horizonMonths,
    start.getDate()
  );
  const hardEnd = rec.endDate
    ? startOfDayLocal(parseIsoDate(rec.endDate))
    : horizonEnd;
  const end = hardEnd < horizonEnd ? hardEnd : horizonEnd;

  const out: ReportOccurrence[] = [];
  const seenDates = new Set<string>();

  const pushIfValid = (rawDate: Date, label: string) => {
    if (out.length >= maxCount) return;
    if (rawDate < start || rawDate > end) return;
    const shifted = applyWeekendShift(toIsoDate(rawDate), rec.weekendShift);
    if (seenDates.has(shifted)) return;
    seenDates.add(shifted);
    out.push(buildOccurrence(rule, shifted, label, out.length + 1, nowIso));
  };

  if (rec.type === "weekly" || rec.type === "biweekly") {
    const stepDays = rec.type === "weekly" ? 7 : 14;
    const targetDow =
      typeof rec.dayOfWeek === "number" ? rec.dayOfWeek : start.getDay();
    const diff = (targetDow - start.getDay() + 7) % 7;
    const cursor = new Date(start);
    cursor.setDate(cursor.getDate() + diff);

    while (cursor <= end && out.length < maxCount) {
      const label =
        rec.type === "weekly"
          ? `Tuần ${String(getIsoWeekNumber(cursor)).padStart(2, "0")}/${cursor.getFullYear()}`
          : `2 tuần · ${String(cursor.getDate()).padStart(2, "0")}/${String(cursor.getMonth() + 1).padStart(2, "0")}`;
      pushIfValid(cursor, label);
      cursor.setDate(cursor.getDate() + stepDays);
    }
    return out;
  }

  if (rec.type === "custom") {
    const step = Math.max(1, rec.customIntervalDays || 30);
    const cursor = new Date(start);
    let idx = 1;
    while (cursor <= end && out.length < maxCount) {
      pushIfValid(cursor, `Kỳ ${idx} (${String(cursor.getDate()).padStart(2, "0")}/${String(cursor.getMonth() + 1).padStart(2, "0")})`);
      cursor.setDate(cursor.getDate() + step);
      idx += 1;
    }
    return out;
  }

  // monthly / quarterly / semiannual / yearly
  const monthStep =
    rec.type === "monthly"
      ? 1
      : rec.type === "quarterly"
        ? 3
        : rec.type === "semiannual"
          ? 6
          : 12;

  let monthOffset = 0;
  while (out.length < maxCount) {
    const totalMonths = start.getFullYear() * 12 + start.getMonth() + monthOffset;
    const year = Math.floor(totalMonths / 12);
    const monthIndex = totalMonths % 12;
    const maxDay = lastDayOfMonth(year, monthIndex);
    const targetDay = rec.useLastDayOfMonth
      ? maxDay
      : Math.min(Math.max(1, rec.dueDayOfMonth ?? start.getDate()), maxDay);
    const candidate = new Date(year, monthIndex, targetDay);
    if (candidate > end) break;

    let label = `Tháng ${String(monthIndex + 1).padStart(2, "0")}/${year}`;
    if (rec.type === "quarterly") {
      label = `Quý ${Math.floor(monthIndex / 3) + 1}/${year}`;
    } else if (rec.type === "semiannual") {
      label = `${monthIndex < 6 ? "6T đầu" : "6T cuối"} ${year}`;
    } else if (rec.type === "yearly") {
      label = `Năm ${year}`;
    }

    pushIfValid(candidate, label);
    monthOffset += monthStep;
    if (monthOffset > 120) break;
  }

  return out;
}

export function formatShortDateVi(isoDate: string): string {
  const d = parseIsoDate(isoDate);
  return `${String(d.getDate()).padStart(2, "0")}/${String(d.getMonth() + 1).padStart(2, "0")}/${d.getFullYear()}`;
}

export function formatDueDeltaLabel(daysDelta: number): string {
  if (daysDelta < 0) return `Trễ ${Math.abs(daysDelta)} ngày`;
  if (daysDelta === 0) return "Hôm nay";
  return `Còn ${daysDelta} ngày`;
}

export function formatRecurrenceSummary(rule: ReportRule): string {
  const rec = rule.recurrence;
  if (rec.type === "weekly" || rec.type === "biweekly") {
    const dayName =
      typeof rec.dayOfWeek === "number"
        ? WEEKDAY_NAMES_VI[rec.dayOfWeek]
        : "Thứ Hai";
    return `${RECURRENCE_LABELS[rec.type]} (${dayName})`;
  }
  if (rec.type === "custom") {
    return `Mỗi ${rec.customIntervalDays || 30} ngày`;
  }
  if (rec.useLastDayOfMonth) {
    return `${RECURRENCE_LABELS[rec.type]} (ngày cuối tháng)`;
  }
  if (typeof rec.dueDayOfMonth === "number") {
    return `${RECURRENCE_LABELS[rec.type]} (ngày ${rec.dueDayOfMonth})`;
  }
  return RECURRENCE_LABELS[rec.type];
}

export function formatRemindDaysSummary(days: number[], time: string): string {
  if (days.length === 0) return `Không nhắc trước (${time})`;
  const sorted = Array.from(new Set(days)).sort((a, b) => b - a);
  const parts = sorted.map((d) => (d === 0 ? "đúng hạn" : `${d} ngày`));
  return `Trước ${parts.join(", ")} · ${time}`;
}

export interface CalendarDayCell {
  iso: string;
  date: Date;
  day: number;
  inCurrentMonth: boolean;
  isToday: boolean;
  lunarDay: number;
  lunarMonth: number;
  lunarLabel: string;
}

/**
 * Build Monday-first 6-row (42 cells) calendar grid with accurate Vietnamese lunar dates.
 */
export function buildMonthGrid(
  year: number,
  monthIndex: number,
  today = new Date()
): CalendarDayCell[] {
  const todayIso = toIsoDate(today);
  const firstOfMonth = new Date(year, monthIndex, 1);
  const startOffset = (firstOfMonth.getDay() + 6) % 7;
  const gridStart = new Date(year, monthIndex, 1 - startOffset);

  const cells: CalendarDayCell[] = [];
  for (let i = 0; i < 42; i++) {
    const d = new Date(
      gridStart.getFullYear(),
      gridStart.getMonth(),
      gridStart.getDate() + i
    );
    const lunar = convertSolarToLunar(d.getDate(), d.getMonth() + 1, d.getFullYear(), 7);
    const lunarLabel =
      lunar.day === 1 ? `${lunar.day}/${lunar.month}` : `${lunar.day}`;
    cells.push({
      iso: toIsoDate(d),
      date: d,
      day: d.getDate(),
      inCurrentMonth: d.getMonth() === monthIndex,
      isToday: toIsoDate(d) === todayIso,
      lunarDay: lunar.day,
      lunarMonth: lunar.month,
      lunarLabel,
    });
  }
  return cells;
}

/**
 * Build Monday-first 7-day week around `anchorDate`.
 */
export function buildWeekDays(
  anchorDate: Date,
  today = new Date()
): CalendarDayCell[] {
  const todayIso = toIsoDate(today);
  const offset = (anchorDate.getDay() + 6) % 7;
  const monday = new Date(
    anchorDate.getFullYear(),
    anchorDate.getMonth(),
    anchorDate.getDate() - offset
  );

  const days: CalendarDayCell[] = [];
  for (let i = 0; i < 7; i++) {
    const d = new Date(monday.getFullYear(), monday.getMonth(), monday.getDate() + i);
    const lunar = convertSolarToLunar(d.getDate(), d.getMonth() + 1, d.getFullYear(), 7);
    days.push({
      iso: toIsoDate(d),
      date: d,
      day: d.getDate(),
      inCurrentMonth: true,
      isToday: toIsoDate(d) === todayIso,
      lunarDay: lunar.day,
      lunarMonth: lunar.month,
      lunarLabel: lunar.day === 1 ? `${lunar.day}/${lunar.month}` : `${lunar.day}`,
    });
  }
  return days;
}

export function buildReportsOverviewFromSnapshot(
  snapshot: ReportsSnapshot,
  today = new Date()
): ReportsOverviewState {
  const ruleMap = new Map(snapshot.rules.map((r) => [r.id, r]));
  const catMap = new Map(snapshot.categories.map((c) => [c.id, c]));

  let overdueCount = 0;
  let dueSoonCount = 0;
  const upcomingItems: UpcomingReportPreviewItem[] = [];

  for (const occ of snapshot.occurrences) {
    const rule = ruleMap.get(occ.ruleId);
    if (rule && rule.status !== "active") continue;
    const status = computeOccurrenceStatus(occ, today);
    if (status === "completed") continue;
    const delta = diffCalendarDays(occ.due_date, today);
    if (status === "overdue") overdueCount += 1;
    else if (status === "due_soon") dueSoonCount += 1;

    const categoryId = occ.ruleSnapshot?.categoryId ?? rule?.categoryId ?? "";
    const category = catMap.get(categoryId);

    upcomingItems.push({
      id: occ.id,
      title: occ.ruleSnapshot?.title ?? rule?.title ?? "Báo cáo định kỳ",
      categoryName: category?.name ?? "Chưa phân loại",
      categoryColor: category?.color ?? "#475569",
      dueDate: occ.due_date,
      daysDelta: delta,
      attachmentCount: rule?.attachments.length ?? 0,
      status:
        status === "overdue"
          ? "overdue"
          : status === "due_soon"
            ? "due_soon"
            : "upcoming",
    });
  }

  upcomingItems.sort((a, b) => a.daysDelta - b.daysDelta);

  return {
    status: "ready",
    errorMessage: null,
    overdueCount,
    dueSoonCount,
    upcomingItems: upcomingItems.slice(0, 5),
  };
}

export type TimelineBucketKey = "overdue" | "next_7_days" | "this_month" | "later";

export interface TimelineEntry {
  occ: ReportOccurrence;
  rule: ReportRule | undefined;
  category: ReportCategory | undefined;
  title: string;
  recipient: string;
  status: ComputedOccurrenceStatus;
  daysDelta: number;
  bucket: TimelineBucketKey;
}

/**
 * Strictly partitions open occurrences of active rules into 4 mutually exclusive buckets.
 * Every open occurrence appears in EXACTLY ONE group.
 */
export function partitionTimelineOccurrences(
  occurrences: ReportOccurrence[],
  rules: ReportRule[],
  categories: ReportCategory[],
  today = new Date()
): Record<TimelineBucketKey, TimelineEntry[]> {
  const ruleMap = new Map(rules.map((r) => [r.id, r]));
  const catMap = new Map(categories.map((c) => [c.id, c]));
  const buckets: Record<TimelineBucketKey, TimelineEntry[]> = {
    overdue: [],
    next_7_days: [],
    this_month: [],
    later: [],
  };

  const todayMonth = today.getMonth();
  const todayYear = today.getFullYear();

  for (const occ of occurrences) {
    if (occ.completed_at !== null) continue;
    const rule = ruleMap.get(occ.ruleId);
    if (rule && rule.status !== "active") continue;

    const status = computeOccurrenceStatus(occ, today);
    const daysDelta = diffCalendarDays(occ.due_date, today);
    const dueDate = parseIsoDate(occ.due_date);

    let bucket: TimelineBucketKey;
    if (daysDelta < 0) {
      bucket = "overdue";
    } else if (daysDelta <= 7) {
      bucket = "next_7_days";
    } else if (dueDate.getFullYear() === todayYear && dueDate.getMonth() === todayMonth) {
      bucket = "this_month";
    } else {
      bucket = "later";
    }

    const categoryId = occ.ruleSnapshot?.categoryId ?? rule?.categoryId ?? "";
    buckets[bucket].push({
      occ,
      rule,
      category: catMap.get(categoryId),
      title: occ.ruleSnapshot?.title ?? rule?.title ?? "Báo cáo định kỳ",
      recipient: occ.ruleSnapshot?.recipient ?? rule?.recipient ?? "",
      status,
      daysDelta,
      bucket,
    });
  }

  for (const key of Object.keys(buckets) as TimelineBucketKey[]) {
    buckets[key].sort((a, b) => a.daysDelta - b.daysDelta);
  }

  return buckets;
}

export type StatsPeriod = "month" | "quarter" | "year";

export interface ReportStatsResult {
  activeRulesCount: number;
  totalOccurrences: number;
  completedCount: number;
  onTimeCount: number;
  onTimeRate: number;
  urgentCount: number;
  statusCounts: {
    completed: number;
    overdue: number;
    due_soon: number;
    upcoming: number;
  };
  monthlySeries: {
    month: number;
    label: string;
    completed: number;
    overdue: number;
    open: number;
  }[];
  categorySeries: {
    categoryId: string;
    name: string;
    color: string;
    total: number;
    completed: number;
    overdue: number;
  }[];
  lateRules: {
    ruleId: string;
    title: string;
    categoryName: string;
    categoryColor: string;
    lateCount: number;
    totalCount: number;
    onTimeRate: number;
  }[];
}

export function computeReportStats(
  snapshot: ReportsSnapshot,
  period: StatsPeriod,
  today = new Date()
): ReportStatsResult {
  const year = today.getFullYear();
  const month = today.getMonth();
  const quarter = Math.floor(month / 3);

  const inPeriod = (iso: string) => {
    const d = parseIsoDate(iso);
    if (d.getFullYear() !== year) return false;
    if (period === "month") return d.getMonth() === month;
    if (period === "quarter") return Math.floor(d.getMonth() / 3) === quarter;
    return true;
  };

  const ruleMap = new Map(snapshot.rules.map((r) => [r.id, r]));
  const catMap = new Map(snapshot.categories.map((c) => [c.id, c]));
  const activeRulesCount = snapshot.rules.filter((r) => r.status === "active").length;

  const statusCounts = { completed: 0, overdue: 0, due_soon: 0, upcoming: 0 };
  let totalOccurrences = 0;
  let completedCount = 0;
  let onTimeCount = 0;
  let urgentCount = 0;

  const catTotals = new Map<
    string,
    { categoryId: string; name: string; color: string; total: number; completed: number; overdue: number }
  >();
  const ruleLateMap = new Map<
    string,
    { ruleId: string; title: string; categoryName: string; categoryColor: string; lateCount: number; totalCount: number; onTimeCount: number }
  >();

  const monthlySeries = Array.from({ length: 12 }, (_, idx) => ({
    month: idx + 1,
    label: `T${idx + 1}`,
    completed: 0,
    overdue: 0,
    open: 0,
  }));

  for (const occ of snapshot.occurrences) {
    const due = parseIsoDate(occ.due_date);
    const st = computeOccurrenceStatus(occ, today);

    // 12-month series always reflects full current year
    if (due.getFullYear() === year) {
      const m = monthlySeries[due.getMonth()];
      if (st === "completed") m.completed += 1;
      else if (st === "overdue") m.overdue += 1;
      else m.open += 1;
    }

    if (!inPeriod(occ.due_date)) continue;

    totalOccurrences += 1;
    const rule = ruleMap.get(occ.ruleId);
    const catId = occ.ruleSnapshot?.categoryId ?? rule?.categoryId ?? "uncat";
    const cat = catMap.get(catId);
    const catEntry = catTotals.get(catId) ?? {
      categoryId: catId,
      name: cat?.name ?? "Chưa phân loại",
      color: cat?.color ?? "#475569",
      total: 0,
      completed: 0,
      overdue: 0,
    };
    catEntry.total += 1;

    const ruleEntry = ruleLateMap.get(occ.ruleId) ?? {
      ruleId: occ.ruleId,
      title: occ.ruleSnapshot?.title ?? rule?.title ?? "Báo cáo định kỳ",
      categoryName: cat?.name ?? "Chưa phân loại",
      categoryColor: cat?.color ?? "#475569",
      lateCount: 0,
      totalCount: 0,
      onTimeCount: 0,
    };
    ruleEntry.totalCount += 1;

    if (st === "completed") {
      completedCount += 1;
      statusCounts.completed += 1;
      catEntry.completed += 1;
      const doneDate = occ.completed_at ? new Date(occ.completed_at) : due;
      const wasLate = diffCalendarDays(occ.due_date, doneDate) < 0;
      if (wasLate) {
        ruleEntry.lateCount += 1;
      } else {
        onTimeCount += 1;
        ruleEntry.onTimeCount += 1;
      }
    } else if (st === "overdue") {
      statusCounts.overdue += 1;
      urgentCount += 1;
      catEntry.overdue += 1;
      ruleEntry.lateCount += 1;
    } else if (st === "due_soon") {
      statusCounts.due_soon += 1;
      urgentCount += 1;
    } else {
      statusCounts.upcoming += 1;
    }

    catTotals.set(catId, catEntry);
    ruleLateMap.set(occ.ruleId, ruleEntry);
  }

  const onTimeRate =
    completedCount > 0 ? Math.round((onTimeCount / completedCount) * 100) : 0;

  const categorySeries = Array.from(catTotals.values()).sort(
    (a, b) => b.total - a.total
  );

  const lateRules = Array.from(ruleLateMap.values())
    .filter((r) => r.lateCount > 0)
    .map((r) => ({
      ruleId: r.ruleId,
      title: r.title,
      categoryName: r.categoryName,
      categoryColor: r.categoryColor,
      lateCount: r.lateCount,
      totalCount: r.totalCount,
      onTimeRate:
        r.totalCount > 0 ? Math.round((r.onTimeCount / r.totalCount) * 100) : 0,
    }))
    .sort((a, b) => b.lateCount - a.lateCount);

  return {
    activeRulesCount,
    totalOccurrences,
    completedCount,
    onTimeCount,
    onTimeRate,
    urgentCount,
    statusCounts,
    monthlySeries,
    categorySeries,
    lateRules,
  };
}
