import { useCallback, useEffect, useState } from "react";
import {
  AlertCircle,
  BarChart3,
  CalendarDays,
  GitBranch,
  ListChecks,
  Plus,
} from "lucide-react";
import { Button } from "@/components/ui/Button";
import { EmptyState } from "@/components/ui/EmptyState";
import { ThemeLoader } from "@/components/ui/ThemeArtwork";
import { useAppStore, type ReportsTabId } from "@/store/useAppStore";
import { ReportCalendarTab } from "@/modules/reports/ReportCalendarTab";
import { ReportRuleDrawer } from "@/modules/reports/ReportRuleDrawer";
import { ReportRulesTab } from "@/modules/reports/ReportRulesTab";
import { ReportStatsTab } from "@/modules/reports/ReportStatsTab";
import { ReportTimelineTab } from "@/modules/reports/ReportTimelineTab";
import { buildReportsOverviewFromSnapshot } from "@/modules/reports/reportDateUtils";
import {
  createEmptyReportsAdapter,
  type ReportRule,
  type ReportRuleStatus,
  type ReportsSnapshot,
  type SaveReportRuleInput,
} from "@/modules/reports/types";

const REPORT_TABS: {
  id: ReportsTabId;
  label: string;
  icon: typeof CalendarDays;
}[] = [
  { id: "calendar", label: "Lịch", icon: CalendarDays },
  { id: "rules", label: "Đầu mục định kỳ", icon: ListChecks },
  { id: "timeline", label: "Dòng thời gian", icon: GitBranch },
  { id: "stats", label: "Thống kê", icon: BarChart3 },
];

// Singleton temporary adapter (zero fake data; swaps cleanly for SQLite adapter later).
const reportsAdapter = createEmptyReportsAdapter();

export function ReportsModule() {
  const [activeTab, setActiveTab] = useState<ReportsTabId>("calendar");
  const [snapshot, setSnapshot] = useState<ReportsSnapshot>({
    categories: [],
    rules: [],
    occurrences: [],
  });
  const [loadState, setLoadState] = useState<"loading" | "ready" | "error">("loading");
  const [errorMessage, setErrorMessage] = useState<string | null>(null);

  const [drawerOpen, setDrawerOpen] = useState(false);
  const [editingRule, setEditingRule] = useState<ReportRule | null>(null);
  const [initialStartDate, setInitialStartDate] = useState<string | undefined>(undefined);

  const visualTheme = useAppStore((s) => s.visualTheme);
  const setReportsOverview = useAppStore((s) => s.setReportsOverview);
  const reportsCreateRequested = useAppStore((s) => s.reportsCreateRequested);
  const clearReportsCreateRequest = useAppStore((s) => s.clearReportsCreateRequest);
  const reportsInitialTab = useAppStore((s) => s.reportsInitialTab);
  const clearReportsInitialTab = useAppStore((s) => s.clearReportsInitialTab);
  const addToast = useAppStore((s) => s.addToast);

  const applySnapshot = useCallback(
    (next: ReportsSnapshot) => {
      setSnapshot(next);
      setReportsOverview(buildReportsOverviewFromSnapshot(next));
      setLoadState("ready");
      setErrorMessage(null);
    },
    [setReportsOverview]
  );

  const loadData = useCallback(async () => {
    setLoadState("loading");
    setErrorMessage(null);
    try {
      const next = await reportsAdapter.loadSnapshot();
      applySnapshot(next);
    } catch (err) {
      setLoadState("error");
      const msg =
        err instanceof Error ? err.message : "Không thể tải dữ liệu Lịch & Báo cáo.";
      setErrorMessage(msg);
      setReportsOverview({
        status: "error",
        errorMessage: msg,
        overdueCount: 0,
        dueSoonCount: 0,
        upcomingItems: [],
      });
    }
  }, [applySnapshot, setReportsOverview]);

  useEffect(() => {
    void loadData();
  }, [loadData]);

  useEffect(() => {
    if (!reportsCreateRequested) return;
    clearReportsCreateRequest();
    setEditingRule(null);
    setInitialStartDate(undefined);
    setDrawerOpen(true);
  }, [reportsCreateRequested, clearReportsCreateRequest]);

  useEffect(() => {
    if (!reportsInitialTab) return;
    setActiveTab(reportsInitialTab);
    clearReportsInitialTab();
  }, [reportsInitialTab, clearReportsInitialTab]);

  const openCreateDrawer = (isoDate?: string) => {
    setEditingRule(null);
    setInitialStartDate(isoDate);
    setDrawerOpen(true);
  };

  const openEditDrawer = (rule: ReportRule) => {
    setEditingRule(rule);
    setInitialStartDate(undefined);
    setDrawerOpen(true);
  };

  const handleCreateCategory = async (input: { name: string; color: string }) => {
    const created = await reportsAdapter.saveCategory(input);
    const next = await reportsAdapter.loadSnapshot();
    applySnapshot(next);
    addToast("success", "Đã tạo loại báo cáo mới", created.name);
    return created;
  };

  const handleSaveRule = async (input: SaveReportRuleInput) => {
    const next = await reportsAdapter.saveRule(input);
    applySnapshot(next);
    addToast(
      "success",
      input.id ? "Đã cập nhật đầu mục báo cáo" : "Đã tạo lịch báo cáo mới",
      input.title
    );
  };

  const handleToggleRuleStatus = async (
    ruleId: string,
    nextStatus: ReportRuleStatus
  ) => {
    const next = await reportsAdapter.setRuleStatus(ruleId, nextStatus);
    applySnapshot(next);
    addToast(
      "info",
      nextStatus === "paused" ? "Đã tạm dừng đầu mục" : "Đã tiếp tục theo dõi"
    );
  };

  const handleDuplicateRule = async (ruleId: string) => {
    const next = await reportsAdapter.duplicateRule(ruleId);
    applySnapshot(next);
    addToast("success", "Đã nhân bản đầu mục (trạng thái Tạm dừng)");
  };

  const handleDeleteRule = async (ruleId: string) => {
    const next = await reportsAdapter.deleteRule(ruleId);
    applySnapshot(next);
    addToast("info", "Đã xóa đầu mục báo cáo định kỳ");
  };

  const handleMarkCompleted = async (occId: string, completed = true) => {
    const next = await reportsAdapter.markOccurrenceCompleted(occId, completed);
    applySnapshot(next);
    addToast(
      "success",
      completed ? "Đã đánh dấu hoàn thành riêng kỳ này" : "Đã mở lại kỳ báo cáo"
    );
  };

  const handleSnoozeOneDay = async (occId: string, untilIso: string) => {
    const next = await reportsAdapter.snoozeOccurrence(occId, untilIso);
    applySnapshot(next);
    addToast("info", "Đã hoãn nhắc kỳ báo cáo thêm 1 ngày");
  };

  return (
    <div className="w-full px-5 xl:px-6 2xl:px-8 py-5 flex flex-col gap-5 flex-1">
      {/* Module tab bar */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div
          role="tablist"
          aria-label="Các mục trong Lịch và Báo cáo"
          className="inline-flex flex-wrap items-center gap-1 p-1 rounded-xl bg-slate-100 border border-workspace-border"
        >
          {REPORT_TABS.map((tab) => {
            const Icon = tab.icon;
            const isActive = activeTab === tab.id;
            return (
              <button
                key={tab.id}
                role="tab"
                type="button"
                aria-selected={isActive}
                onClick={() => setActiveTab(tab.id)}
                className={`h-8 px-3 rounded-lg inline-flex items-center gap-1.5 text-xs font-medium transition-colors whitespace-nowrap ${
                  isActive
                    ? "bg-white text-workspace-primary shadow-sm font-semibold"
                    : "text-workspace-muted hover:text-workspace-ink"
                }`}
              >
                <Icon className="w-3.5 h-3.5 shrink-0" />
                {tab.label}
              </button>
            );
          })}
        </div>

        <Button
          variant="primary"
          size="sm"
          icon={<Plus className="w-3.5 h-3.5" />}
          onClick={() => openCreateDrawer()}
        >
          Tạo lịch báo cáo
        </Button>
      </div>

      {loadState === "loading" && (
        <div className="bg-white border border-workspace-border rounded-xl p-14 flex flex-col items-center justify-center gap-3 text-center">
          <ThemeLoader
            visualTheme={visualTheme}
            label="Đang tải dữ liệu Lịch & Báo cáo"
          />
          <p className="text-xs font-medium text-workspace-muted">
            Đang tải dữ liệu Lịch &amp; Báo cáo...
          </p>
        </div>
      )}

      {loadState === "error" && (
        <EmptyState
          icon={<AlertCircle className="w-6 h-6 text-status-danger" />}
          title="Không thể tải dữ liệu Lịch & Báo cáo"
          description={errorMessage || "Đã xảy ra lỗi khi đọc dữ liệu. Vui lòng thử lại."}
          action={
            <Button variant="secondary" size="sm" onClick={() => void loadData()}>
              Thử lại
            </Button>
          }
        />
      )}

      {loadState === "ready" && activeTab === "calendar" && (
        <ReportCalendarTab
          categories={snapshot.categories}
          rules={snapshot.rules}
          occurrences={snapshot.occurrences}
          onCreateForDate={(iso) => openCreateDrawer(iso)}
          onMarkCompleted={handleMarkCompleted}
          onSnoozeOneDay={handleSnoozeOneDay}
        />
      )}

      {loadState === "ready" && activeTab === "rules" && (
        <ReportRulesTab
          categories={snapshot.categories}
          rules={snapshot.rules}
          occurrences={snapshot.occurrences}
          onCreate={() => openCreateDrawer()}
          onEdit={openEditDrawer}
          onToggleStatus={handleToggleRuleStatus}
          onDuplicate={handleDuplicateRule}
          onDelete={handleDeleteRule}
          onMarkCompleted={handleMarkCompleted}
        />
      )}

      {loadState === "ready" && activeTab === "timeline" && (
        <ReportTimelineTab
          categories={snapshot.categories}
          rules={snapshot.rules}
          occurrences={snapshot.occurrences}
          onCreate={() => openCreateDrawer()}
          onMarkCompleted={handleMarkCompleted}
          onSnoozeOneDay={handleSnoozeOneDay}
        />
      )}

      {loadState === "ready" && activeTab === "stats" && (
        <ReportStatsTab snapshot={snapshot} />
      )}

      <ReportRuleDrawer
        open={drawerOpen}
        editingRule={editingRule}
        initialStartDate={initialStartDate}
        categories={snapshot.categories}
        onClose={() => setDrawerOpen(false)}
        onCreateCategory={handleCreateCategory}
        onSaveRule={handleSaveRule}
      />
    </div>
  );
}

export default ReportsModule;
