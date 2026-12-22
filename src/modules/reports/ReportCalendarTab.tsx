import { useMemo, useState } from "react";
import { createPortal } from "react-dom";
import {
  CalendarDays,
  CheckCircle2,
  ChevronLeft,
  ChevronRight,
  Clock,
  FileText,
  LayoutTemplate,
  Paperclip,
  Plus,
  Search,
  X,
} from "lucide-react";
import { MoonPhase } from "@/components/sen/moon-phase";
import { StatusStamp } from "@/components/sen/status-stamp";
import { Button } from "@/components/ui/Button";
import { EmptyState } from "@/components/ui/EmptyState";
import { useAppStore } from "@/store/useAppStore";
import { convertSolarToLunar, getCanChiYear } from "@/utils/vietnameseCalendar";
import {
  buildMonthGrid,
  buildWeekDays,
  computeOccurrenceStatus,
  diffCalendarDays,
  formatDueDeltaLabel,
  formatShortDateVi,
  parseIsoDate,
  toIsoDate,
} from "@/modules/reports/reportDateUtils";
import type {
  ComputedOccurrenceStatus,
  ReportCategory,
  ReportOccurrence,
  ReportRule,
} from "@/modules/reports/types";

type CalendarMode = "month" | "week" | "list";
type StatusFilter = "all" | "overdue" | "due_soon" | "upcoming" | "completed";

const WEEKDAY_HEADERS = ["T2", "T3", "T4", "T5", "T6", "T7", "CN"];

const STATUS_META: Record<
  ComputedOccurrenceStatus,
  { label: string; dotClass: string; badgeClass: string }
> = {
  overdue: {
    label: "Quá hạn",
    dotClass: "bg-status-danger",
    badgeClass: "bg-red-50 text-red-700 border-red-200",
  },
  due_soon: {
    label: "Sắp hạn",
    dotClass: "bg-status-warning",
    badgeClass: "bg-amber-50 text-amber-800 border-amber-200",
  },
  upcoming: {
    label: "Sắp tới",
    dotClass: "bg-workspace-primary",
    badgeClass: "bg-blue-50 text-blue-700 border-blue-200",
  },
  snoozed: {
    label: "Đang hoãn",
    dotClass: "bg-slate-400",
    badgeClass: "bg-slate-100 text-workspace-muted border-workspace-border",
  },
  completed: {
    label: "Hoàn thành",
    dotClass: "bg-status-success",
    badgeClass: "bg-green-50 text-green-700 border-green-200",
  },
};

interface EnrichedOccurrence {
  occ: ReportOccurrence;
  rule: ReportRule | undefined;
  category: ReportCategory | undefined;
  title: string;
  recipient: string;
  status: ComputedOccurrenceStatus;
  daysDelta: number;
}

interface ReportCalendarTabProps {
  categories: ReportCategory[];
  rules: ReportRule[];
  occurrences: ReportOccurrence[];
  onCreateForDate: (isoDate: string) => void;
  onMarkCompleted: (occId: string, completed?: boolean) => Promise<void>;
  onSnoozeOneDay: (occId: string, untilIso: string) => Promise<void>;
}

export function ReportCalendarTab({
  categories,
  rules,
  occurrences,
  onCreateForDate,
  onMarkCompleted,
  onSnoozeOneDay,
}: ReportCalendarTabProps) {
  const visualTheme = useAppStore((s) => s.visualTheme);
  const templates = useAppStore((s) => s.templates);
  const createNewDocument = useAppStore((s) => s.createNewDocument);
  const openRecentFile = useAppStore((s) => s.openRecentFile);
  const addToast = useAppStore((s) => s.addToast);

  const [mode, setMode] = useState<CalendarMode>("month");
  const [cursorDate, setCursorDate] = useState(() => new Date());
  const [categoryFilter, setCategoryFilter] = useState("all");
  const [statusFilter, setStatusFilter] = useState<StatusFilter>("all");
  const [query, setQuery] = useState("");
  const [selectedDayIso, setSelectedDayIso] = useState<string | null>(null);

  const today = useMemo(() => new Date(), []);
  const tomorrowIso = useMemo(() => {
    const d = new Date();
    d.setDate(d.getDate() + 1);
    return toIsoDate(d);
  }, []);

  const enriched = useMemo<EnrichedOccurrence[]>(() => {
    const ruleMap = new Map(rules.map((r) => [r.id, r]));
    const catMap = new Map(categories.map((c) => [c.id, c]));
    const q = query.trim().toLowerCase();

    return occurrences
      .map((occ) => {
        const rule = ruleMap.get(occ.ruleId);
        const categoryId = occ.ruleSnapshot?.categoryId ?? rule?.categoryId ?? "";
        const category = catMap.get(categoryId);
        const title = occ.ruleSnapshot?.title ?? rule?.title ?? "Báo cáo định kỳ";
        const recipient = occ.ruleSnapshot?.recipient ?? rule?.recipient ?? "";
        const status = computeOccurrenceStatus(occ, today);
        const daysDelta = diffCalendarDays(occ.due_date, today);
        return { occ, rule, category, title, recipient, status, daysDelta };
      })
      .filter((item) => {
        if (categoryFilter !== "all" && item.category?.id !== categoryFilter) {
          return false;
        }
        if (statusFilter !== "all" && item.status !== statusFilter) {
          return false;
        }
        if (!q) return true;
        return (
          item.title.toLowerCase().includes(q) ||
          item.recipient.toLowerCase().includes(q) ||
          (item.category?.name ?? "").toLowerCase().includes(q)
        );
      })
      .sort((a, b) => a.occ.due_date.localeCompare(b.occ.due_date));
  }, [occurrences, rules, categories, categoryFilter, statusFilter, query, today]);

  const byDate = useMemo(() => {
    const map = new Map<string, EnrichedOccurrence[]>();
    for (const item of enriched) {
      const list = map.get(item.occ.due_date) ?? [];
      list.push(item);
      map.set(item.occ.due_date, list);
    }
    return map;
  }, [enriched]);

  const monthCells = useMemo(
    () => buildMonthGrid(cursorDate.getFullYear(), cursorDate.getMonth(), today),
    [cursorDate, today]
  );

  const weekCells = useMemo(() => buildWeekDays(cursorDate, today), [cursorDate, today]);

  const selectedDayItems = selectedDayIso ? byDate.get(selectedDayIso) ?? [] : [];
  const selectedLunar = useMemo(() => {
    if (!selectedDayIso) return null;
    const d = parseIsoDate(selectedDayIso);
    const l = convertSolarToLunar(d.getDate(), d.getMonth() + 1, d.getFullYear(), 7);
    return { ...l, canChi: getCanChiYear(l.year) };
  }, [selectedDayIso]);

  const handleNavigate = (dir: -1 | 1) => {
    setCursorDate((prev) => {
      if (mode === "week") {
        return new Date(prev.getFullYear(), prev.getMonth(), prev.getDate() + dir * 7);
      }
      return new Date(prev.getFullYear(), prev.getMonth() + dir, 1);
    });
  };

  const headingLabel =
    mode === "week"
      ? `${formatShortDateVi(weekCells[0].iso)} – ${formatShortDateVi(weekCells[6].iso)}`
      : `Tháng ${cursorDate.getMonth() + 1}, ${cursorDate.getFullYear()}`;

  const handleOpenReference = (item: EnrichedOccurrence) => {
    const refAtt = item.rule?.attachments.find((a) => a.role === "reference");
    if (!refAtt) {
      addToast("info", "Chưa gắn văn bản căn cứ", "Hãy sửa đầu mục để đính kèm văn bản căn cứ.");
      return;
    }
    if (refAtt.sourceTemplateId) {
      const tpl = templates.find((t) => t.id === refAtt.sourceTemplateId);
      if (tpl) {
        createNewDocument(tpl.moduleType, tpl);
        return;
      }
    }
    if (refAtt.path && !refAtt.path.startsWith("template://")) {
      const ext = refAtt.name.toLowerCase().endsWith(".pdf")
        ? "pdf"
        : refAtt.name.toLowerCase().endsWith(".xlsx") ||
            refAtt.name.toLowerCase().endsWith(".xls")
          ? "xlsx"
          : "docx";
      void openRecentFile({
        id: -1,
        path: refAtt.path,
        name: refAtt.name,
        fileType: ext,
        sizeBytes: refAtt.sizeBytes ?? 0,
        lastOpenedAt: new Date().toISOString(),
        pinned: false,
        exists: true,
      });
      return;
    }
    addToast(
      "info",
      "Chưa kết nối kho tệp nội bộ",
      `Văn bản căn cứ "${refAtt.name}" sẽ mở trực tiếp khi nối backend ở giai đoạn sau.`
    );
  };

  const handleStartFromTemplate = (item: EnrichedOccurrence) => {
    const tplAtt = item.rule?.attachments.find((a) => a.role === "template");
    if (tplAtt?.sourceTemplateId) {
      const tpl = templates.find((t) => t.id === tplAtt.sourceTemplateId);
      if (tpl) {
        createNewDocument(tpl.moduleType, tpl);
        return;
      }
    }
    createNewDocument("docx");
  };

  return (
    <div className="flex flex-col gap-4">
      {/* Controls bar */}
      <div className="bg-white border border-workspace-border rounded-xl p-3 flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2">
          <div className="inline-flex rounded-lg bg-slate-100 p-0.5 border border-workspace-border">
            {(
              [
                { id: "month", label: "Tháng" },
                { id: "week", label: "Tuần" },
                { id: "list", label: "Danh sách" },
              ] as const
            ).map((opt) => (
              <button
                key={opt.id}
                type="button"
                onClick={() => setMode(opt.id)}
                className={`h-7 px-3 rounded-md text-xs font-medium transition-colors ${
                  mode === opt.id
                    ? "bg-white text-workspace-primary shadow-sm font-semibold"
                    : "text-workspace-muted hover:text-workspace-ink"
                }`}
              >
                {opt.label}
              </button>
            ))}
          </div>

          <div className="flex items-center gap-1">
            <button
              type="button"
              onClick={() => handleNavigate(-1)}
              aria-label="Kỳ trước"
              className="w-8 h-8 rounded-lg border border-workspace-border hover:bg-slate-50 flex items-center justify-center text-workspace-ink"
            >
              <ChevronLeft className="w-4 h-4" />
            </button>
            <Button
              variant="secondary"
              size="sm"
              onClick={() => setCursorDate(new Date())}
            >
              Hôm nay
            </Button>
            <button
              type="button"
              onClick={() => handleNavigate(1)}
              aria-label="Kỳ sau"
              className="w-8 h-8 rounded-lg border border-workspace-border hover:bg-slate-50 flex items-center justify-center text-workspace-ink"
            >
              <ChevronRight className="w-4 h-4" />
            </button>
          </div>

          <span className="text-sm font-semibold text-workspace-ink px-1">
            {headingLabel}
          </span>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          <div className="relative">
            <Search className="w-3.5 h-3.5 text-workspace-muted absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder="Tìm tên báo cáo..."
              className="h-8 w-44 pl-8 pr-2.5 rounded-lg border border-workspace-border text-xs focus:outline-none focus:ring-2 focus:ring-workspace-primary/25"
            />
          </div>

          <select
            value={categoryFilter}
            onChange={(e) => setCategoryFilter(e.target.value)}
            aria-label="Lọc theo loại"
            className="h-8 px-2.5 rounded-lg border border-workspace-border text-xs bg-white"
          >
            <option value="all">Tất cả loại</option>
            {categories.map((cat) => (
              <option key={cat.id} value={cat.id}>
                {cat.name}
              </option>
            ))}
          </select>

          <select
            value={statusFilter}
            onChange={(e) => setStatusFilter(e.target.value as StatusFilter)}
            aria-label="Lọc theo trạng thái"
            className="h-8 px-2.5 rounded-lg border border-workspace-border text-xs bg-white"
          >
            <option value="all">Tất cả trạng thái</option>
            <option value="overdue">Quá hạn</option>
            <option value="due_soon">Sắp hạn (7 ngày)</option>
            <option value="upcoming">Sắp tới</option>
            <option value="completed">Hoàn thành</option>
          </select>
        </div>
      </div>

      {/* Month View */}
      {mode === "month" && (
        <div className="bg-white border border-workspace-border rounded-xl overflow-hidden shadow-card">
          <div className="grid grid-cols-7 border-b border-workspace-border bg-slate-50">
            {WEEKDAY_HEADERS.map((label, idx) => (
              <div
                key={label}
                className={`py-2 text-center text-xs font-semibold ${
                  idx === 6 ? "text-status-danger" : "text-workspace-muted"
                }`}
              >
                {label}
              </div>
            ))}
          </div>

          <div className="grid grid-cols-7 divide-x divide-y divide-slate-100">
            {monthCells.map((cell) => {
              const items = byDate.get(cell.iso) ?? [];
              const counts: Record<ComputedOccurrenceStatus, number> = {
                overdue: 0,
                due_soon: 0,
                upcoming: 0,
                snoozed: 0,
                completed: 0,
              };
              for (const it of items) counts[it.status] += 1;
              const isSelected = selectedDayIso === cell.iso;

              return (
                <button
                  key={cell.iso}
                  type="button"
                  onClick={() => setSelectedDayIso(cell.iso)}
                  className={`min-h-[96px] p-1.5 text-left flex flex-col justify-between gap-1 transition-colors ${
                    !cell.inCurrentMonth
                      ? "bg-slate-50/60 opacity-55"
                      : items.length > 0
                        ? "bg-blue-50/40 hover:bg-slate-50"
                        : "bg-white hover:bg-slate-50"
                  } ${isSelected ? "ring-2 ring-inset ring-workspace-primary" : ""}`}
                >
                  <div className="flex items-start justify-between gap-1 w-full">
                    <span
                      className={`inline-flex items-center justify-center min-w-[24px] h-6 px-1.5 rounded-full text-xs font-semibold tabular-nums ${
                        cell.isToday
                          ? "bg-workspace-primary text-white"
                          : "text-workspace-ink"
                      }`}
                    >
                      {cell.day}
                    </span>
                    <div className="flex items-center gap-1">
                      {items.length > 0 && (
                        <span className="text-[10px] font-semibold px-1.5 py-0.5 rounded-full bg-slate-100 text-workspace-ink tabular-nums">
                          {items.length}
                        </span>
                      )}
                      {visualTheme === "vn" && (
                        <span
                          className={`text-[10px] font-medium tabular-nums ${
                            cell.lunarDay === 1 || cell.lunarDay === 15
                              ? "text-amber-700 dark:text-amber-300 font-semibold"
                              : "text-workspace-muted"
                          }`}
                        >
                          {cell.lunarLabel}
                        </span>
                      )}
                    </div>
                  </div>

                  {items.length > 0 && (
                    <div className="flex flex-col gap-1 w-full">
                      {items.slice(0, 2).map((ev) => (
                        <div
                          key={ev.occ.id}
                          className={`flex items-center gap-1.5 px-1.5 py-0.5 rounded text-[10px] font-medium border truncate ${STATUS_META[ev.status].badgeClass}`}
                          title={`${ev.title} (${ev.occ.periodLabel})`}
                        >
                          <span
                            aria-hidden="true"
                            className={`w-1.5 h-1.5 rounded-full shrink-0 ${STATUS_META[ev.status].dotClass}`}
                          />
                          <span className="truncate">{ev.title}</span>
                        </div>
                      ))}

                      <div className="flex flex-wrap items-center justify-between gap-1">
                        {items.length > 2 ? (
                          <span className="text-[10px] font-semibold text-workspace-primary px-1">
                            +{items.length - 2} khác
                          </span>
                        ) : (
                          <span />
                        )}
                        <div className="flex gap-1">
                          {(["overdue", "due_soon", "upcoming", "completed"] as const).map(
                            (st) =>
                              counts[st] > 0 && (
                                <span
                                  key={st}
                                  className="inline-flex items-center gap-0.5 text-[9px] font-semibold text-workspace-muted tabular-nums"
                                  title={`${counts[st]} ${STATUS_META[st].label.toLowerCase()}`}
                                >
                                  <span
                                    aria-hidden="true"
                                    className={`w-1.5 h-1.5 rounded-full ${STATUS_META[st].dotClass}`}
                                  />
                                  {counts[st]}
                                </span>
                              )
                          )}
                        </div>
                      </div>
                    </div>
                  )}
                </button>
              );
            })}
          </div>
        </div>
      )}

      {/* Week View */}
      {mode === "week" && (
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-7 gap-3">
          {weekCells.map((cell) => {
            const items = byDate.get(cell.iso) ?? [];
            return (
              <div
                key={cell.iso}
                className="bg-white border border-workspace-border rounded-xl p-3 flex flex-col gap-2 min-h-[220px]"
              >
                <button
                  type="button"
                  onClick={() => setSelectedDayIso(cell.iso)}
                  className="flex items-center justify-between gap-1 pb-2 border-b border-slate-100 text-left"
                >
                  <span className="text-xs font-semibold text-workspace-ink tabular-nums">
                    {cell.day}/{cell.date.getMonth() + 1}
                  </span>
                  {visualTheme === "vn" && (
                    <span className="text-[10px] text-amber-700 dark:text-amber-300 tabular-nums">
                      ÂL {cell.lunarLabel}
                    </span>
                  )}
                </button>

                {items.length === 0 ? (
                  <p className="text-[11px] text-workspace-muted py-4 text-center">
                    Trống
                  </p>
                ) : (
                  <div className="flex flex-col gap-1.5">
                    {items.map((item) => (
                      <button
                        key={item.occ.id}
                        type="button"
                        onClick={() => setSelectedDayIso(cell.iso)}
                        className="p-2 rounded-lg border border-workspace-border hover:bg-slate-50 text-left flex flex-col gap-1"
                      >
                        <span className="text-xs font-medium text-workspace-ink line-clamp-2">
                          {item.title}
                        </span>
                        <span
                          className={`self-start text-[10px] font-semibold px-1.5 py-0.5 rounded border ${STATUS_META[item.status].badgeClass}`}
                        >
                          {STATUS_META[item.status].label}
                        </span>
                      </button>
                    ))}
                  </div>
                )}
              </div>
            );
          })}
        </div>
      )}

      {/* List View */}
      {mode === "list" &&
        (enriched.length === 0 ? (
          <EmptyState
            icon={<CalendarDays className="w-6 h-6" />}
            title="Chưa có kỳ báo cáo nào khớp bộ lọc"
            description="Tạo đầu mục báo cáo định kỳ để theo dõi hạn nộp theo ngày, tuần hoặc tháng."
            action={
              <Button
                variant="secondary"
                size="sm"
                icon={<Plus className="w-4 h-4" />}
                onClick={() => onCreateForDate(toIsoDate(today))}
              >
                Tạo lịch báo cáo
              </Button>
            }
          />
        ) : (
          <div className="bg-white border border-workspace-border rounded-xl overflow-hidden shadow-card divide-y divide-slate-100">
            {enriched.map((item) => (
              <button
                key={item.occ.id}
                type="button"
                onClick={() => setSelectedDayIso(item.occ.due_date)}
                className="w-full px-4 py-3 text-left hover:bg-slate-50 transition-colors flex flex-wrap items-center justify-between gap-3"
              >
                <div className="min-w-0 flex-1">
                  <div className="flex items-center gap-2">
                    <span className="text-sm font-medium text-workspace-ink truncate">
                      {item.title}
                    </span>
                    <span
                      className={`shrink-0 text-[11px] font-semibold px-2 py-0.5 rounded-md border ${STATUS_META[item.status].badgeClass}`}
                    >
                      {STATUS_META[item.status].label}
                    </span>
                  </div>
                  <div className="mt-0.5 flex flex-wrap items-center gap-3 text-xs text-workspace-muted">
                    <span className="inline-flex items-center gap-1.5">
                      <span
                        className="w-2 h-2 rounded-full"
                        style={{ backgroundColor: item.category?.color ?? "#475569" }}
                      />
                      {item.category?.name ?? "Chưa phân loại"}
                    </span>
                    {item.recipient && <span>Gửi: {item.recipient}</span>}
                    {item.rule && item.rule.attachments.length > 0 && (
                      <span className="inline-flex items-center gap-1 tabular-nums">
                        <Paperclip className="w-3 h-3" />
                        {item.rule.attachments.length} tệp
                      </span>
                    )}
                  </div>
                </div>

                <div className="text-right shrink-0">
                  <div className="text-xs font-semibold text-workspace-ink tabular-nums">
                    {formatShortDateVi(item.occ.due_date)}
                  </div>
                  <div className="text-[11px] text-workspace-muted tabular-nums">
                    {item.status === "completed"
                      ? "Đã xong"
                      : formatDueDeltaLabel(item.daysDelta)}
                  </div>
                </div>
              </button>
            ))}
          </div>
        ))}

      {/* Day Detail Drawer */}
      {selectedDayIso &&
        createPortal(
          <div
            className="no-print fixed inset-0 z-[105] flex justify-end bg-slate-900/35 backdrop-blur-[1px]"
            role="dialog"
            aria-modal="true"
            aria-label="Chi tiết ngày báo cáo"
            onClick={() => setSelectedDayIso(null)}
          >
            <div
              className="vn-modal-panel w-full max-w-md h-full bg-white border-l border-workspace-border shadow-2xl flex flex-col"
              onClick={(e) => e.stopPropagation()}
            >
              <div className="shrink-0 px-5 py-4 border-b border-workspace-border flex items-start justify-between gap-3">
                <div className="flex items-center gap-4 min-w-0">
                  {visualTheme === "vn" && selectedLunar && (
                    <MoonPhase
                      day={selectedLunar.day}
                      size={66}
                      caption={false}
                      color="#f5d98e"
                      shade="#334155"
                      className="shrink-0"
                    />
                  )}
                  <div className="min-w-0">
                    <h3 className="text-base font-semibold text-workspace-ink">
                      Ngày {formatShortDateVi(selectedDayIso)}
                    </h3>
                    {visualTheme === "vn" && selectedLunar && (
                      <p className="text-xs font-medium text-amber-800 dark:text-amber-300 mt-0.5">
                        {selectedLunar.day} tháng {selectedLunar.month}
                        {selectedLunar.isLeap ? " (Nhuận)" : ""} Âm lịch ·{" "}
                        {selectedLunar.canChi}
                      </p>
                    )}
                    <p className="text-xs text-workspace-muted mt-0.5">
                      {selectedDayItems.length} kỳ báo cáo
                    </p>
                  </div>
                </div>

                <button
                  type="button"
                  onClick={() => setSelectedDayIso(null)}
                  aria-label="Đóng chi tiết ngày"
                  className="p-1.5 rounded-lg text-workspace-muted hover:text-workspace-ink hover:bg-slate-100"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>

              <div className="flex-1 overflow-y-auto p-5 flex flex-col gap-3">
                {selectedDayItems.length === 0 ? (
                  <div className="py-10 text-center flex flex-col items-center gap-3">
                    <CalendarDays className="w-7 h-7 text-workspace-muted" />
                    <p className="text-sm font-medium text-workspace-ink">
                      Không có kỳ báo cáo nào trong ngày này
                    </p>
                    <Button
                      variant="secondary"
                      size="sm"
                      icon={<Plus className="w-3.5 h-3.5" />}
                      onClick={() => {
                        const target = selectedDayIso;
                        setSelectedDayIso(null);
                        onCreateForDate(target);
                      }}
                    >
                      Tạo lịch cho ngày này
                    </Button>
                  </div>
                ) : (
                  selectedDayItems.map((item) => (
                    <div
                      key={item.occ.id}
                      className="relative overflow-hidden rounded-xl border border-workspace-border bg-white p-4 flex flex-col gap-3 shadow-sm"
                    >
                      {visualTheme === "vn" &&
                        (item.status === "completed" || item.status === "overdue") && (
                          <div className="pointer-events-none select-none absolute -right-1 top-2 opacity-20">
                            <StatusStamp
                              size={12}
                              tilt={-10}
                              wear={0.3}
                              inView={false}
                              multiply={false}
                              color={item.status === "completed" ? "#16a34a" : "#dc2626"}
                            >
                              {item.status === "completed" ? "ĐÃ XONG" : "QUÁ HẠN"}
                            </StatusStamp>
                          </div>
                        )}

                      <div className="relative z-10">
                        <div className="flex items-center gap-2 flex-wrap">
                          <span
                            className={`text-[11px] font-semibold px-2 py-0.5 rounded-md border ${STATUS_META[item.status].badgeClass}`}
                          >
                            {STATUS_META[item.status].label}
                          </span>
                          <span className="inline-flex items-center gap-1.5 text-xs text-workspace-muted">
                            <span
                              className="w-2 h-2 rounded-full"
                              style={{ backgroundColor: item.category?.color ?? "#475569" }}
                            />
                            {item.category?.name ?? "Chưa phân loại"}
                          </span>
                        </div>
                        <h4 className="mt-2 text-sm font-semibold text-workspace-ink">
                          {item.title}
                        </h4>
                        <p className="text-[11px] font-medium text-workspace-primary mt-0.5">
                          {item.occ.periodLabel} · Hạn {formatShortDateVi(item.occ.due_date)}
                        </p>
                        {item.recipient && (
                          <p className="text-xs text-workspace-muted mt-0.5">
                            Đơn vị nhận: {item.recipient}
                          </p>
                        )}
                      </div>

                      <div className="relative z-10 flex flex-wrap gap-2">
                        <Button
                          variant="secondary"
                          size="sm"
                          icon={<FileText className="w-3.5 h-3.5" />}
                          onClick={() => handleOpenReference(item)}
                        >
                          Xem văn bản căn cứ
                        </Button>
                        <Button
                          variant="secondary"
                          size="sm"
                          icon={<LayoutTemplate className="w-3.5 h-3.5" />}
                          onClick={() => handleStartFromTemplate(item)}
                        >
                          Bắt đầu làm từ mẫu
                        </Button>
                        {(item.status === "overdue" || item.status === "due_soon") && (
                          <Button
                            variant="secondary"
                            size="sm"
                            icon={<Clock className="w-3.5 h-3.5" />}
                            onClick={() => void onSnoozeOneDay(item.occ.id, tomorrowIso)}
                          >
                            Hoãn 1 ngày
                          </Button>
                        )}
                        <Button
                          variant={item.status === "completed" ? "ghost" : "primary"}
                          size="sm"
                          icon={<CheckCircle2 className="w-3.5 h-3.5" />}
                          onClick={() =>
                            void onMarkCompleted(
                              item.occ.id,
                              item.status !== "completed"
                            )
                          }
                        >
                          {item.status === "completed"
                            ? "Mở lại kỳ này"
                            : "Hoàn thành kỳ này"}
                        </Button>
                      </div>
                    </div>
                  ))
                )}
              </div>

              <div className="shrink-0 px-5 py-3 bg-slate-50 border-t border-workspace-border flex justify-end">
                <Button
                  variant="secondary"
                  size="sm"
                  icon={<Plus className="w-3.5 h-3.5" />}
                  onClick={() => {
                    const target = selectedDayIso;
                    setSelectedDayIso(null);
                    onCreateForDate(target);
                  }}
                >
                  Thêm lịch ngày này
                </Button>
              </div>
            </div>
          </div>,
          document.body
        )}
    </div>
  );
}
