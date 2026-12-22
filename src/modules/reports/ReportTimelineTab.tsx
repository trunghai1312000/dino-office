import { useMemo } from "react";
import { CheckCircle2, Clock, GitBranch, Paperclip, Plus } from "lucide-react";
import { Timeline } from "@/components/sen/timeline";
import { Button } from "@/components/ui/Button";
import { EmptyState } from "@/components/ui/EmptyState";
import { useAppStore } from "@/store/useAppStore";
import {
  formatDueDeltaLabel,
  formatShortDateVi,
  partitionTimelineOccurrences,
  toIsoDate,
  type TimelineBucketKey,
  type TimelineEntry,
} from "@/modules/reports/reportDateUtils";
import type {
  ReportCategory,
  ReportOccurrence,
  ReportRule,
} from "@/modules/reports/types";

const BUCKET_META: Record<
  TimelineBucketKey,
  { label: string; color: string; badgeClass: string }
> = {
  overdue: {
    label: "Quá hạn",
    color: "#dc2626",
    badgeClass: "bg-red-50 text-red-700 border-red-200",
  },
  next_7_days: {
    label: "7 ngày tới",
    color: "#d97706",
    badgeClass: "bg-amber-50 text-amber-800 border-amber-200",
  },
  this_month: {
    label: "Trong tháng",
    color: "#2563eb",
    badgeClass: "bg-blue-50 text-blue-700 border-blue-200",
  },
  later: {
    label: "Xa hơn",
    color: "#64748b",
    badgeClass: "bg-slate-100 text-workspace-muted border-workspace-border",
  },
};

const BUCKET_ORDER: TimelineBucketKey[] = [
  "overdue",
  "next_7_days",
  "this_month",
  "later",
];

interface ReportTimelineTabProps {
  categories: ReportCategory[];
  rules: ReportRule[];
  occurrences: ReportOccurrence[];
  onCreate: () => void;
  onMarkCompleted: (occId: string, completed?: boolean) => Promise<void>;
  onSnoozeOneDay: (occId: string, untilIso: string) => Promise<void>;
}

export function ReportTimelineTab({
  categories,
  rules,
  occurrences,
  onCreate,
  onMarkCompleted,
  onSnoozeOneDay,
}: ReportTimelineTabProps) {
  const visualTheme = useAppStore((s) => s.visualTheme);

  const buckets = useMemo(
    () => partitionTimelineOccurrences(occurrences, rules, categories),
    [occurrences, rules, categories]
  );

  const totalOpen =
    buckets.overdue.length +
    buckets.next_7_days.length +
    buckets.this_month.length +
    buckets.later.length;

  const tomorrowIso = useMemo(() => {
    const d = new Date();
    d.setDate(d.getDate() + 1);
    return toIsoDate(d);
  }, []);

  if (totalOpen === 0) {
    return (
      <EmptyState
        className="min-h-[340px]"
        icon={<GitBranch className="w-6 h-6" />}
        title="Không có kỳ báo cáo nào đang chờ"
        description="Tất cả các kỳ đã hoàn thành hoặc bạn chưa tạo đầu mục báo cáo định kỳ nào."
        action={
          <Button
            variant="secondary"
            size="sm"
            icon={<Plus className="w-4 h-4" />}
            onClick={onCreate}
          >
            Tạo lịch báo cáo
          </Button>
        }
      />
    );
  }

  const renderEntryCard = (entry: TimelineEntry) => (
    <div className="mt-1.5 rounded-xl border border-workspace-border bg-white p-3.5 shadow-sm flex flex-col sm:flex-row sm:items-center justify-between gap-3">
      <div className="min-w-0 flex-1 flex flex-col gap-1">
        <div className="flex flex-wrap items-center gap-2 text-xs text-workspace-muted">
          <span className="inline-flex items-center gap-1.5 font-medium">
            <span
              className="w-2 h-2 rounded-full shrink-0"
              style={{ backgroundColor: entry.category?.color ?? "#475569" }}
            />
            {entry.category?.name ?? "Chưa phân loại"}
          </span>
          <span className="px-1.5 py-0.5 rounded bg-slate-100 text-[11px] font-medium text-workspace-ink">
            {entry.occ.periodLabel}
          </span>
          {entry.recipient && <span>Gửi: {entry.recipient}</span>}
          {entry.rule && entry.rule.attachments.length > 0 && (
            <span className="inline-flex items-center gap-1 tabular-nums">
              <Paperclip className="w-3 h-3" />
              {entry.rule.attachments.length} tệp
            </span>
          )}
        </div>
        <div className="text-xs font-medium text-workspace-muted tabular-nums">
          {formatDueDeltaLabel(entry.daysDelta)}
        </div>
      </div>

      <div className="flex flex-wrap items-center gap-1.5 shrink-0">
        {(entry.bucket === "overdue" || entry.bucket === "next_7_days") && (
          <Button
            variant="secondary"
            size="sm"
            icon={<Clock className="w-3.5 h-3.5" />}
            onClick={() => void onSnoozeOneDay(entry.occ.id, tomorrowIso)}
          >
            Hoãn 1 ngày
          </Button>
        )}
        <Button
          variant="primary"
          size="sm"
          icon={<CheckCircle2 className="w-3.5 h-3.5" />}
          onClick={() => void onMarkCompleted(entry.occ.id, true)}
        >
          Hoàn thành kỳ này
        </Button>
      </div>
    </div>
  );

  return (
    <div className="flex flex-col gap-5 pb-6">
      {BUCKET_ORDER.map((key) => {
        const entries = buckets[key];
        if (entries.length === 0) return null;
        const meta = BUCKET_META[key];

        return (
          <section
            key={key}
            className="bg-white border border-workspace-border rounded-xl p-5 shadow-card flex flex-col gap-4"
          >
            <div className="flex items-center justify-between gap-2 pb-2 border-b border-slate-100">
              <div className="flex items-center gap-2.5">
                <span
                  aria-hidden="true"
                  className="w-2.5 h-2.5 rounded-full"
                  style={{ backgroundColor: meta.color }}
                />
                <h3 className="text-sm font-semibold text-workspace-ink">
                  {meta.label}
                </h3>
                <span
                  className={`text-[11px] font-semibold px-2 py-0.5 rounded-full border tabular-nums ${meta.badgeClass}`}
                >
                  {entries.length}
                </span>
              </div>
              <span className="text-[11px] text-workspace-muted">
                Mỗi kỳ chỉ hiển thị ở một nhóm
              </span>
            </div>

            {visualTheme === "vn" ? (
              <Timeline
                color={meta.color}
                once={true}
                anchor={0.95}
                items={entries.map((entry) => ({
                  date: `${formatShortDateVi(entry.occ.due_date)} · ${entry.occ.periodLabel}`,
                  title: entry.title,
                  content: renderEntryCard(entry),
                }))}
              />
            ) : (
              <ol className="relative border-l-2 border-workspace-border ml-2 pl-5 flex flex-col gap-4">
                {entries.map((entry) => (
                  <li key={entry.occ.id} className="relative">
                    <span
                      aria-hidden="true"
                      className="absolute -left-[25px] top-1.5 w-2.5 h-2.5 rounded-full ring-2 ring-white"
                      style={{ backgroundColor: meta.color }}
                    />
                    <div className="text-[11px] font-medium text-workspace-muted tabular-nums">
                      {formatShortDateVi(entry.occ.due_date)} · {entry.occ.periodLabel}
                    </div>
                    <div className="text-sm font-semibold text-workspace-ink mt-0.5">
                      {entry.title}
                    </div>
                    {renderEntryCard(entry)}
                  </li>
                ))}
              </ol>
            )}
          </section>
        );
      })}
    </div>
  );
}
