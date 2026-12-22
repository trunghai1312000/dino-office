import { generateRuleOccurrences } from "@/modules/reports/reportDateUtils";

export type ReportAttachmentRole = "reference" | "template" | "output";

export type AttachmentStorageMode = "copied" | "linked";

export interface ReportAttachment {
  id: string;
  role: ReportAttachmentRole;
  storage_mode: AttachmentStorageMode;
  name: string;
  path: string;
  sourceTemplateId?: string;
  sizeBytes?: number;
  addedAt: string;
}

export type ReportRecurrenceType =
  | "weekly"
  | "biweekly"
  | "monthly"
  | "quarterly"
  | "semiannual"
  | "yearly"
  | "custom";

export type WeekendShiftPolicy = "none" | "prev_friday" | "next_monday";

export type ReportPriority = "low" | "normal" | "high" | "urgent";

export type ReportRuleStatus = "active" | "paused" | "archived";

export interface ReportCategory {
  id: string;
  name: string;
  color: string;
  description?: string;
  createdAt: string;
}

export interface ReportRuleRecurrence {
  type: ReportRecurrenceType;
  dueDayOfMonth?: number;
  useLastDayOfMonth?: boolean;
  /** 0 = Sunday, 1 = Monday, ..., 6 = Saturday */
  dayOfWeek?: number;
  customIntervalDays?: number;
  /** ISO YYYY-MM-DD */
  startDate: string;
  /** ISO YYYY-MM-DD */
  endDate?: string;
  weekendShift: WeekendShiftPolicy;
}

export interface ReportRule {
  id: string;
  title: string;
  categoryId: string;
  recipient: string;
  priority: ReportPriority;
  notes: string;
  status: ReportRuleStatus;
  recurrence: ReportRuleRecurrence;
  /** Days before due date to remind, e.g. [7, 3, 1, 0] */
  remind_days: number[];
  /** HH:mm local time */
  remind_time: string;
  attachments: ReportAttachment[];
  createdAt: string;
  updatedAt: string;
}

export interface ReportOccurrence {
  id: string;
  ruleId: string;
  periodLabel: string;
  /** ISO YYYY-MM-DD */
  due_date: string;
  /** ISO timestamp when completed */
  completed_at: string | null;
  /** ISO YYYY-MM-DD until which reminders are snoozed */
  snoozed_until: string | null;
  outputAttachmentId?: string | null;
  /** Immutable snapshot preserved for completed occurrences when a rule is edited */
  ruleSnapshot?: {
    title: string;
    categoryId: string;
    recipient: string;
  };
  createdAt: string;
  updatedAt: string;
}

/** Derived purely from dates at runtime — never hard-stored in DB */
export type ComputedOccurrenceStatus =
  | "completed"
  | "overdue"
  | "due_soon"
  | "upcoming"
  | "snoozed";

export type ReminderCheckTrigger = "app_open" | "system_wake" | "interval_15m";

export type TrayMenuAction = "open" | "quit";

export interface ReminderSettings {
  minimizeToTrayOnClose: boolean;
  trayFirstCloseNotified: boolean;
  launchAtStartup: boolean;
  singleInstance: boolean;
  osNotificationsEnabled: boolean;
  checkIntervalMinutes: number;
  coalesceMissedReminders: boolean;
  defaultRemindTime: string;
  defaultRemindDays: number[];
}

export const DEFAULT_REMINDER_SETTINGS: ReminderSettings = {
  minimizeToTrayOnClose: true,
  trayFirstCloseNotified: false,
  launchAtStartup: false,
  singleInstance: true,
  osNotificationsEnabled: false,
  checkIntervalMinutes: 15,
  coalesceMissedReminders: true,
  defaultRemindTime: "08:30",
  defaultRemindDays: [7, 3, 1, 0],
};

export const CATEGORY_COLOR_PRESETS = [
  "#2563eb",
  "#059669",
  "#d97706",
  "#dc2626",
  "#7c3aed",
  "#0891b2",
  "#db2777",
  "#475569",
] as const;

export interface ReportsSnapshot {
  categories: ReportCategory[];
  rules: ReportRule[];
  occurrences: ReportOccurrence[];
}

export interface SaveReportRuleInput {
  id?: string;
  title: string;
  categoryId: string;
  recipient: string;
  priority: ReportPriority;
  notes: string;
  status?: ReportRuleStatus;
  recurrence: ReportRuleRecurrence;
  remind_days: number[];
  remind_time: string;
  attachments: ReportAttachment[];
}

export interface ReportsDataAdapter {
  loadSnapshot(): Promise<ReportsSnapshot>;
  saveCategory(input: { name: string; color: string; description?: string }): Promise<ReportCategory>;
  saveRule(input: SaveReportRuleInput): Promise<ReportsSnapshot>;
  setRuleStatus(ruleId: string, status: ReportRuleStatus): Promise<ReportsSnapshot>;
  duplicateRule(ruleId: string): Promise<ReportsSnapshot>;
  deleteRule(ruleId: string): Promise<ReportsSnapshot>;
  markOccurrenceCompleted(occurrenceId: string, completed?: boolean): Promise<ReportsSnapshot>;
  snoozeOccurrence(occurrenceId: string, untilIsoDate: string | null): Promise<ReportsSnapshot>;
  getReminderSettings(): Promise<ReminderSettings>;
  saveReminderSettings(settings: ReminderSettings): Promise<ReminderSettings>;
}

function makeLocalId(prefix: string): string {
  return `${prefix}-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
}

function cloneSnapshot(snapshot: ReportsSnapshot): ReportsSnapshot {
  return {
    categories: snapshot.categories.map((c) => ({ ...c })),
    rules: snapshot.rules.map((r) => ({
      ...r,
      recurrence: { ...r.recurrence },
      remind_days: [...r.remind_days],
      attachments: r.attachments.map((a) => ({ ...a })),
    })),
    occurrences: snapshot.occurrences.map((o) => ({
      ...o,
      ruleSnapshot: o.ruleSnapshot ? { ...o.ruleSnapshot } : undefined,
    })),
  };
}

/**
 * Temporary empty-start adapter used before SQLite + recurrence engine wiring.
 * Starts completely empty (ZERO fake data) while supporting in-memory session CRUD
 * and preserving the invariant that editing a rule NEVER alters completed occurrences.
 */
export function createEmptyReportsAdapter(
  initial?: Partial<ReportsSnapshot>
): ReportsDataAdapter {
  let state: ReportsSnapshot = {
    categories: initial?.categories ? initial.categories.map((c) => ({ ...c })) : [],
    rules: initial?.rules ? initial.rules.map((r) => ({ ...r })) : [],
    occurrences: initial?.occurrences ? initial.occurrences.map((o) => ({ ...o })) : [],
  };
  let reminderSettings: ReminderSettings = {
    ...DEFAULT_REMINDER_SETTINGS,
    defaultRemindDays: [...DEFAULT_REMINDER_SETTINGS.defaultRemindDays],
  };

  return {
    async loadSnapshot() {
      return cloneSnapshot(state);
    },

    async saveCategory(input) {
      const category: ReportCategory = {
        id: makeLocalId("cat"),
        name: input.name.trim(),
        color: input.color,
        description: input.description?.trim(),
        createdAt: new Date().toISOString(),
      };
      state = {
        ...state,
        categories: [...state.categories, category],
      };
      return { ...category };
    },

    async saveRule(input) {
      const nowIso = new Date().toISOString();
      const existingIndex = input.id
        ? state.rules.findIndex((r) => r.id === input.id)
        : -1;

      if (existingIndex >= 0) {
        const previous = state.rules[existingIndex];
        const updatedRule: ReportRule = {
          ...previous,
          title: input.title.trim(),
          categoryId: input.categoryId,
          recipient: input.recipient.trim(),
          priority: input.priority,
          notes: input.notes.trim(),
          status: input.status ?? previous.status,
          recurrence: { ...input.recurrence },
          remind_days: Array.from(new Set(input.remind_days)).sort((a, b) => b - a),
          remind_time: input.remind_time,
          attachments: input.attachments.map((a) => ({ ...a })),
          updatedAt: nowIso,
        };

        const nextRules = [...state.rules];
        nextRules[existingIndex] = updatedRule;

        // Invariant: NEVER mutate occurrences where completed_at !== null.
        // Regenerate uncompleted occurrences from the updated rule, skipping already-completed dates.
        const completedOccs = state.occurrences.filter(
          (occ) => occ.ruleId === updatedRule.id && occ.completed_at !== null
        );
        const completedDates = new Set(completedOccs.map((o) => o.due_date));
        const otherOccs = state.occurrences.filter((occ) => occ.ruleId !== updatedRule.id);
        const generated = generateRuleOccurrences(updatedRule, { nowIso }).filter(
          (occ) => !completedDates.has(occ.due_date)
        );

        state = {
          ...state,
          rules: nextRules,
          occurrences: [...otherOccs, ...completedOccs, ...generated],
        };
      } else {
        const newRule: ReportRule = {
          id: makeLocalId("rule"),
          title: input.title.trim(),
          categoryId: input.categoryId,
          recipient: input.recipient.trim(),
          priority: input.priority,
          notes: input.notes.trim(),
          status: input.status ?? "active",
          recurrence: { ...input.recurrence },
          remind_days: Array.from(new Set(input.remind_days)).sort((a, b) => b - a),
          remind_time: input.remind_time,
          attachments: input.attachments.map((a) => ({ ...a })),
          createdAt: nowIso,
          updatedAt: nowIso,
        };

        const generated = generateRuleOccurrences(newRule, { nowIso });

        state = {
          ...state,
          rules: [newRule, ...state.rules],
          occurrences: [...state.occurrences, ...generated],
        };
      }

      return cloneSnapshot(state);
    },

    async setRuleStatus(ruleId, status) {
      const nowIso = new Date().toISOString();
      const nextRules = state.rules.map((r) =>
        r.id === ruleId ? { ...r, status, updatedAt: nowIso } : r
      );
      const targetRule = nextRules.find((r) => r.id === ruleId);
      let nextOccurrences = state.occurrences;
      if (targetRule) {
        const completedOccs = state.occurrences.filter(
          (o) => o.ruleId === ruleId && o.completed_at !== null
        );
        const otherOccs = state.occurrences.filter((o) => o.ruleId !== ruleId);
        if (status === "active") {
          const completedDates = new Set(completedOccs.map((o) => o.due_date));
          const regenerated = generateRuleOccurrences(targetRule, { nowIso }).filter(
            (o) => !completedDates.has(o.due_date)
          );
          nextOccurrences = [...otherOccs, ...completedOccs, ...regenerated];
        } else {
          nextOccurrences = [...otherOccs, ...completedOccs];
        }
      }
      state = {
        ...state,
        rules: nextRules,
        occurrences: nextOccurrences,
      };
      return cloneSnapshot(state);
    },

    async duplicateRule(ruleId) {
      const source = state.rules.find((r) => r.id === ruleId);
      if (!source) return cloneSnapshot(state);
      const nowIso = new Date().toISOString();
      const copy: ReportRule = {
        ...source,
        id: makeLocalId("rule"),
        title: `${source.title} (bản sao)`,
        status: "paused",
        recurrence: { ...source.recurrence },
        remind_days: [...source.remind_days],
        attachments: source.attachments.map((a) => ({
          ...a,
          id: makeLocalId("att"),
        })),
        createdAt: nowIso,
        updatedAt: nowIso,
      };
      state = {
        ...state,
        rules: [copy, ...state.rules],
      };
      return cloneSnapshot(state);
    },

    async deleteRule(ruleId) {
      state = {
        ...state,
        rules: state.rules.filter((r) => r.id !== ruleId),
        occurrences: state.occurrences.filter((o) => o.ruleId !== ruleId),
      };
      return cloneSnapshot(state);
    },

    async markOccurrenceCompleted(occurrenceId, completed = true) {
      const nowIso = new Date().toISOString();
      state = {
        ...state,
        occurrences: state.occurrences.map((occ) => {
          if (occ.id !== occurrenceId) return occ;
          const rule = state.rules.find((r) => r.id === occ.ruleId);
          return {
            ...occ,
            completed_at: completed ? nowIso : null,
            snoozed_until: completed ? null : occ.snoozed_until,
            ruleSnapshot:
              occ.ruleSnapshot ??
              (rule
                ? {
                    title: rule.title,
                    categoryId: rule.categoryId,
                    recipient: rule.recipient,
                  }
                : undefined),
            updatedAt: nowIso,
          };
        }),
      };
      return cloneSnapshot(state);
    },

    async snoozeOccurrence(occurrenceId, untilIsoDate) {
      const nowIso = new Date().toISOString();
      state = {
        ...state,
        occurrences: state.occurrences.map((occ) =>
          occ.id === occurrenceId && occ.completed_at === null
            ? { ...occ, snoozed_until: untilIsoDate, updatedAt: nowIso }
            : occ
        ),
      };
      return cloneSnapshot(state);
    },

    async getReminderSettings() {
      return {
        ...reminderSettings,
        defaultRemindDays: [...reminderSettings.defaultRemindDays],
      };
    },

    async saveReminderSettings(settings) {
      reminderSettings = {
        ...settings,
        defaultRemindDays: [...settings.defaultRemindDays],
      };
      return {
        ...reminderSettings,
        defaultRemindDays: [...reminderSettings.defaultRemindDays],
      };
    },
  };
}
