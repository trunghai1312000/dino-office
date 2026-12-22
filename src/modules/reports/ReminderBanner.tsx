import { BellRing, Clock } from "lucide-react";
import { Button } from "@/components/ui/Button";
import { useAppStore } from "@/store/useAppStore";

function todayIso(): string {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
}

export function ReminderBanner() {
  const overdueCount = useAppStore((s) => s.reportsOverview.overdueCount);
  const dueSoonCount = useAppStore((s) => s.reportsOverview.dueSoonCount);
  const snoozedUntil = useAppStore((s) => s.reminderBannerSnoozedUntil);
  const openReportsTab = useAppStore((s) => s.openReportsTab);
  const snoozeReminderBannerOneDay = useAppStore(
    (s) => s.snoozeReminderBannerOneDay
  );

  if (overdueCount === 0 && dueSoonCount === 0) return null;
  if (snoozedUntil && snoozedUntil > todayIso()) return null;

  const parts: string[] = [];
  if (overdueCount > 0) parts.push(`${overdueCount} báo cáo quá hạn`);
  if (dueSoonCount > 0) parts.push(`${dueSoonCount} sắp tới hạn`);

  const isOverdue = overdueCount > 0;

  return (
    <div
      role="status"
      aria-live="polite"
      className={`no-print shrink-0 px-5 py-2.5 border-b flex flex-wrap items-center justify-between gap-3 text-xs ${
        isOverdue
          ? "bg-red-50 border-red-200 text-red-700"
          : "bg-amber-50 border-amber-200 text-amber-800"
      }`}
    >
      <div className="flex items-center gap-2 font-medium">
        <BellRing className="w-4 h-4 shrink-0" />
        <span>
          Có <strong>{parts.join(", ")}</strong>.
        </span>
      </div>

      <div className="flex items-center gap-2 shrink-0">
        <Button
          variant="secondary"
          size="sm"
          icon={<Clock className="w-3.5 h-3.5" />}
          onClick={snoozeReminderBannerOneDay}
        >
          Hoãn 1 ngày
        </Button>
        <Button
          variant="primary"
          size="sm"
          onClick={() => openReportsTab("timeline")}
        >
          Xem ngay
        </Button>
      </div>
    </div>
  );
}
