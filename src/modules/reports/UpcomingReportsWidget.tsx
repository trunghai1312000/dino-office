import {
  AlertCircle,
  ArrowRight,
  CalendarClock,
  Paperclip,
  Plus,
} from "lucide-react";
import { Button } from "@/components/ui/Button";
import { ThemeLoader } from "@/components/ui/ThemeArtwork";
import { useAppStore } from "@/store/useAppStore";
import type { UpcomingReportPreviewItem } from "@/types";

function formatDueBadge(item: UpcomingReportPreviewItem): {
  label: string;
  className: string;
} {
  if (item.daysDelta < 0) {
    return {
      label: `Trễ ${Math.abs(item.daysDelta)} ngày`,
      className:
        "bg-red-50 text-red-700 border border-red-200",
    };
  }
  if (item.daysDelta === 0) {
    return {
      label: "Hôm nay",
      className:
        "bg-amber-50 text-amber-800 border border-amber-200",
    };
  }
  return {
    label: `Còn ${item.daysDelta} ngày`,
    className:
      item.status === "due_soon"
        ? "bg-amber-50 text-amber-800 border border-amber-200"
        : "bg-blue-50 text-blue-700 border border-blue-200",
  };
}

export function UpcomingReportsWidget() {
  const visualTheme = useAppStore((s) => s.visualTheme);
  const reportsOverview = useAppStore((s) => s.reportsOverview);
  const refreshReportsOverview = useAppStore((s) => s.refreshReportsOverview);
  const setActiveView = useAppStore((s) => s.setActiveView);
  const openReportsCreate = useAppStore((s) => s.openReportsCreate);

  const visibleItems = reportsOverview.upcomingItems.slice(0, 5);
  const alertCount =
    reportsOverview.overdueCount + reportsOverview.dueSoonCount;

  return (
    <section className="flex flex-col gap-3">
      <div className="flex items-center justify-between gap-2 min-h-[32px]">
        <div className="flex items-center gap-2 min-w-0">
          <h2 className="text-[15px] font-semibold text-workspace-ink truncate">
            Báo cáo sắp tới hạn
          </h2>
          {alertCount > 0 && (
            <span className="text-xs font-semibold text-workspace-ink bg-slate-200/70 px-2 py-0.5 rounded-full tabular-nums shrink-0">
              {alertCount}
            </span>
          )}
        </div>

        <button
          type="button"
          onClick={() => setActiveView("reports")}
          className="inline-flex items-center gap-1 text-xs font-semibold text-workspace-primary hover:text-workspace-primary-hover shrink-0 whitespace-nowrap"
        >
          Xem tất cả
          <ArrowRight className="w-3.5 h-3.5" />
        </button>
      </div>

      <div className="bg-white border border-workspace-border rounded-xl shadow-card overflow-hidden flex flex-col">
        {reportsOverview.status === "loading" && (
          <div className="py-10 px-4 flex flex-col items-center justify-center gap-3 text-center">
            <ThemeLoader
              visualTheme={visualTheme}
              label="Đang tải báo cáo sắp tới hạn"
            />
            <p className="text-xs font-medium text-workspace-muted">
              Đang tải lịch báo cáo...
            </p>
          </div>
        )}

        {reportsOverview.status === "error" && (
          <div className="py-8 px-5 flex flex-col items-center justify-center text-center gap-3">
            <div className="w-10 h-10 rounded-xl bg-red-50 text-status-danger flex items-center justify-center">
              <AlertCircle className="w-5 h-5" />
            </div>
            <div>
              <p className="text-sm font-semibold text-workspace-ink">
                Không tải được lịch báo cáo
              </p>
              <p className="mt-1 text-xs text-workspace-muted">
                {reportsOverview.errorMessage || "Vui lòng thử lại sau."}
              </p>
            </div>
            <Button
              variant="secondary"
              size="sm"
              onClick={refreshReportsOverview}
            >
              Thử lại
            </Button>
          </div>
        )}

        {(reportsOverview.status === "idle" ||
          reportsOverview.status === "ready") &&
          visibleItems.length === 0 && (
            <div className="py-8 px-5 flex flex-col items-center justify-center text-center gap-3">
              <div className="w-11 h-11 rounded-xl bg-blue-50 text-workspace-primary flex items-center justify-center">
                <CalendarClock className="w-5 h-5" />
              </div>
              <div>
                <p className="text-sm font-semibold text-workspace-ink">
                  Chưa có kỳ báo cáo nào
                </p>
                <p className="mt-1 text-xs text-workspace-muted leading-relaxed">
                  Tạo lịch định kỳ để theo dõi hạn nộp và tệp căn cứ ngay tại
                  Trang chủ.
                </p>
              </div>
              <Button
                variant="secondary"
                size="sm"
                icon={<Plus className="w-3.5 h-3.5" />}
                onClick={openReportsCreate}
              >
                Tạo lịch
              </Button>
            </div>
          )}

        {reportsOverview.status === "ready" && visibleItems.length > 0 && (
          <>
            <div className="divide-y divide-slate-100">
              {visibleItems.map((item) => {
                const due = formatDueBadge(item);
                return (
                  <button
                    key={item.id}
                    type="button"
                    onClick={() => setActiveView("reports")}
                    className="w-full text-left px-4 py-3 hover:bg-slate-50 transition-colors flex flex-col gap-2"
                  >
                    <div className="flex items-start justify-between gap-2">
                      <span className="text-sm font-medium text-workspace-ink line-clamp-1">
                        {item.title}
                      </span>
                      <span
                        className={`shrink-0 text-[11px] font-semibold px-2 py-0.5 rounded-md whitespace-nowrap tabular-nums ${due.className}`}
                      >
                        {due.label}
                      </span>
                    </div>

                    <div className="flex items-center justify-between gap-2 text-xs text-workspace-muted">
                      <span className="inline-flex items-center gap-1.5 min-w-0 truncate">
                        <span
                          aria-hidden="true"
                          className="w-2 h-2 rounded-full shrink-0"
                          style={{ backgroundColor: item.categoryColor }}
                        />
                        <span className="truncate">{item.categoryName}</span>
                      </span>

                      {item.attachmentCount > 0 && (
                        <span
                          className="inline-flex items-center gap-1 shrink-0 tabular-nums"
                          title={`${item.attachmentCount} tệp đính kèm`}
                        >
                          <Paperclip className="w-3 h-3" />
                          {item.attachmentCount}
                        </span>
                      )}
                    </div>
                  </button>
                );
              })}
            </div>

            <div className="px-4 py-2.5 bg-slate-50 border-t border-workspace-border flex items-center justify-between gap-2">
              <Button
                variant="secondary"
                size="sm"
                icon={<Plus className="w-3.5 h-3.5" />}
                onClick={openReportsCreate}
              >
                Tạo lịch
              </Button>
              <button
                type="button"
                onClick={() => setActiveView("reports")}
                className="text-xs font-semibold text-workspace-primary hover:text-workspace-primary-hover"
              >
                Xem tất cả
              </button>
            </div>
          </>
        )}
      </div>
    </section>
  );
}
