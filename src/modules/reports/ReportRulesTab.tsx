import { useMemo, useState } from "react";
import {
  CheckCircle2,
  Copy,
  History,
  ListChecks,
  Paperclip,
  PauseCircle,
  Pencil,
  PlayCircle,
  Plus,
  Search,
  Trash2,
} from "lucide-react";
import { Button } from "@/components/ui/Button";
import { EmptyState } from "@/components/ui/EmptyState";
import { Modal } from "@/components/ui/Modal";
import {
  PRIORITY_LABELS,
  computeOccurrenceStatus,
  formatRecurrenceSummary,
  formatRemindDaysSummary,
  formatShortDateVi,
} from "@/modules/reports/reportDateUtils";
import type {
  ReportCategory,
  ReportOccurrence,
  ReportRule,
  ReportRuleStatus,
} from "@/modules/reports/types";

interface ReportRulesTabProps {
  categories: ReportCategory[];
  rules: ReportRule[];
  occurrences: ReportOccurrence[];
  onCreate: () => void;
  onEdit: (rule: ReportRule) => void;
  onToggleStatus: (ruleId: string, nextStatus: ReportRuleStatus) => Promise<void>;
  onDuplicate: (ruleId: string) => Promise<void>;
  onDelete: (ruleId: string) => Promise<void>;
  onMarkCompleted: (occId: string, completed?: boolean) => Promise<void>;
}

export function ReportRulesTab({
  categories,
  rules,
  occurrences,
  onCreate,
  onEdit,
  onToggleStatus,
  onDuplicate,
  onDelete,
  onMarkCompleted,
}: ReportRulesTabProps) {
  const [query, setQuery] = useState("");
  const [categoryFilter, setCategoryFilter] = useState("all");
  const [statusFilter, setStatusFilter] = useState<"all" | "active" | "paused">("all");
  const [historyRule, setHistoryRule] = useState<ReportRule | null>(null);
  const [pendingDeleteRule, setPendingDeleteRule] = useState<ReportRule | null>(null);

  const catMap = useMemo(
    () => new Map(categories.map((c) => [c.id, c])),
    [categories]
  );

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    return rules.filter((rule) => {
      if (categoryFilter !== "all" && rule.categoryId !== categoryFilter) return false;
      if (statusFilter !== "all" && rule.status !== statusFilter) return false;
      if (!q) return true;
      return (
        rule.title.toLowerCase().includes(q) ||
        rule.recipient.toLowerCase().includes(q) ||
        (catMap.get(rule.categoryId)?.name ?? "").toLowerCase().includes(q)
      );
    });
  }, [rules, categoryFilter, statusFilter, query, catMap]);

  const historyItems = useMemo(() => {
    if (!historyRule) return [];
    return occurrences
      .filter((o) => o.ruleId === historyRule.id)
      .sort((a, b) => b.due_date.localeCompare(a.due_date));
  }, [historyRule, occurrences]);

  return (
    <div className="flex flex-col gap-4">
      {/* Filter bar */}
      <div className="bg-white border border-workspace-border rounded-xl p-3 flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-2">
          <div className="relative">
            <Search className="w-3.5 h-3.5 text-workspace-muted absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder="Tìm đầu mục, đơn vị nhận..."
              className="h-8 w-52 pl-8 pr-2.5 rounded-lg border border-workspace-border text-xs focus:outline-none focus:ring-2 focus:ring-workspace-primary/25"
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
            onChange={(e) => setStatusFilter(e.target.value as "all" | "active" | "paused")}
            aria-label="Lọc theo trạng thái"
            className="h-8 px-2.5 rounded-lg border border-workspace-border text-xs bg-white"
          >
            <option value="all">Tất cả trạng thái</option>
            <option value="active">Đang theo dõi</option>
            <option value="paused">Tạm dừng</option>
          </select>
        </div>

        <Button
          variant="primary"
          size="sm"
          icon={<Plus className="w-3.5 h-3.5" />}
          onClick={onCreate}
        >
          Tạo đầu mục
        </Button>
      </div>

      {/* Rules list */}
      {filtered.length === 0 ? (
        <EmptyState
          className="min-h-[300px]"
          icon={<ListChecks className="w-6 h-6" />}
          title={
            rules.length === 0
              ? "Chưa có đầu mục định kỳ"
              : "Không tìm thấy đầu mục phù hợp"
          }
          description={
            rules.length === 0
              ? "Tạo đầu mục báo cáo đầu tiên kèm chu kỳ lặp, mốc nhắc nhở và tệp căn cứ."
              : "Thử thay đổi từ khóa tìm kiếm hoặc bỏ bớt bộ lọc."
          }
          action={
            rules.length === 0 ? (
              <Button
                variant="secondary"
                size="sm"
                icon={<Plus className="w-4 h-4" />}
                onClick={onCreate}
              >
                Tạo đầu mục đầu tiên
              </Button>
            ) : undefined
          }
        />
      ) : (
        <div className="bg-white border border-workspace-border rounded-xl overflow-hidden shadow-card divide-y divide-slate-100">
          {filtered.map((rule) => {
            const cat = catMap.get(rule.categoryId);
            const isPaused = rule.status === "paused";
            const ruleOccs = occurrences.filter((o) => o.ruleId === rule.id);
            const openOccs = ruleOccs
              .filter((o) => o.completed_at === null)
              .sort((a, b) => a.due_date.localeCompare(b.due_date));
            const doneCount = ruleOccs.length - openOccs.length;
            const nextOcc = openOccs[0] ?? null;

            return (
              <div
                key={rule.id}
                className="px-5 py-4 flex flex-col lg:flex-row lg:items-center justify-between gap-4 hover:bg-slate-50 transition-colors"
              >
                <div className="min-w-0 flex-1 flex flex-col gap-1.5">
                  <div className="flex flex-wrap items-center gap-2">
                    <span className="text-sm font-semibold text-workspace-ink">
                      {rule.title}
                    </span>
                    <span
                      className={`text-[11px] font-semibold px-2 py-0.5 rounded-md border ${
                        isPaused
                          ? "bg-slate-100 text-workspace-muted border-workspace-border"
                          : "bg-green-50 text-green-700 border-green-200"
                      }`}
                    >
                      {isPaused ? "Tạm dừng" : "Đang theo dõi"}
                    </span>
                    <span className="text-[11px] font-medium px-2 py-0.5 rounded-md bg-slate-100 text-workspace-muted">
                      {PRIORITY_LABELS[rule.priority]}
                    </span>
                  </div>

                  <div className="flex flex-wrap items-center gap-x-4 gap-y-1 text-xs text-workspace-muted">
                    <span className="inline-flex items-center gap-1.5">
                      <span
                        className="w-2 h-2 rounded-full"
                        style={{ backgroundColor: cat?.color ?? "#475569" }}
                      />
                      {cat?.name ?? "Chưa phân loại"}
                    </span>
                    <span>{formatRecurrenceSummary(rule)}</span>
                    <span>{formatRemindDaysSummary(rule.remind_days, rule.remind_time)}</span>
                    <span className="inline-flex items-center gap-1 tabular-nums">
                      <Paperclip className="w-3 h-3" />
                      {rule.attachments.length} tệp
                    </span>
                    <span className="tabular-nums">
                      Đã xong: <strong className="text-workspace-ink">{doneCount}</strong> · Chờ:{" "}
                      <strong className="text-workspace-ink">{openOccs.length}</strong>
                    </span>
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-1.5 shrink-0">
                  {nextOcc && !isPaused && (
                    <Button
                      variant="primary"
                      size="sm"
                      icon={<CheckCircle2 className="w-3.5 h-3.5" />}
                      onClick={() => void onMarkCompleted(nextOcc.id, true)}
                      title={`Đánh dấu hoàn thành riêng ${nextOcc.periodLabel} (${formatShortDateVi(nextOcc.due_date)})`}
                    >
                      Xong {nextOcc.periodLabel}
                    </Button>
                  )}
                  <Button
                    variant="secondary"
                    size="sm"
                    icon={<Pencil className="w-3.5 h-3.5" />}
                    onClick={() => onEdit(rule)}
                  >
                    Sửa
                  </Button>
                  <Button
                    variant="secondary"
                    size="sm"
                    icon={
                      isPaused ? (
                        <PlayCircle className="w-3.5 h-3.5" />
                      ) : (
                        <PauseCircle className="w-3.5 h-3.5" />
                      )
                    }
                    onClick={() =>
                      void onToggleStatus(rule.id, isPaused ? "active" : "paused")
                    }
                  >
                    {isPaused ? "Tiếp tục" : "Tạm dừng"}
                  </Button>
                  <Button
                    variant="ghost"
                    size="sm"
                    icon={<Copy className="w-3.5 h-3.5" />}
                    onClick={() => void onDuplicate(rule.id)}
                  >
                    Nhân bản
                  </Button>
                  <Button
                    variant="ghost"
                    size="sm"
                    icon={<History className="w-3.5 h-3.5" />}
                    onClick={() => setHistoryRule(rule)}
                  >
                    Lịch sử
                  </Button>
                  <Button
                    variant="ghost"
                    size="sm"
                    icon={<Trash2 className="w-3.5 h-3.5" />}
                    className="text-workspace-muted hover:text-status-danger hover:bg-red-50"
                    onClick={() => setPendingDeleteRule(rule)}
                    aria-label={`Xóa ${rule.title}`}
                  >
                    Xóa
                  </Button>
                </div>
              </div>
            );
          })}
        </div>
      )}

      {/* Delete confirmation modal */}
      <Modal
        open={Boolean(pendingDeleteRule)}
        title="Xóa đầu mục định kỳ?"
        description={
          pendingDeleteRule
            ? `Đầu mục "${pendingDeleteRule.title}" và các kỳ liên quan sẽ bị xóa khỏi danh sách. Bạn chắc chắn muốn xóa?`
            : undefined
        }
        onClose={() => setPendingDeleteRule(null)}
        footer={
          <>
            <Button
              variant="secondary"
              size="sm"
              onClick={() => setPendingDeleteRule(null)}
            >
              Hủy
            </Button>
            <Button
              variant="danger"
              size="sm"
              onClick={async () => {
                if (!pendingDeleteRule) return;
                const id = pendingDeleteRule.id;
                setPendingDeleteRule(null);
                await onDelete(id);
              }}
            >
              Xóa đầu mục
            </Button>
          </>
        }
      />

      {/* History Modal */}
      <Modal
        open={Boolean(historyRule)}
        size="lg"
        title={historyRule ? `Lịch sử: ${historyRule.title}` : "Lịch sử báo cáo"}
        description="Các kỳ đã đánh dấu hoàn thành được giữ nguyên khi chỉnh sửa quy tắc."
        onClose={() => setHistoryRule(null)}
        footer={
          <Button variant="secondary" size="sm" onClick={() => setHistoryRule(null)}>
            Đóng
          </Button>
        }
      >
        {historyItems.length === 0 ? (
          <p className="py-6 text-center text-xs text-workspace-muted">
            Chưa có kỳ nào được tạo cho đầu mục này.
          </p>
        ) : (
          <div className="divide-y divide-slate-100">
            {historyItems.map((occ) => {
              const st = computeOccurrenceStatus(occ);
              return (
                <div
                  key={occ.id}
                  className="py-3 flex items-center justify-between gap-3 text-xs"
                >
                  <div>
                    <div className="font-semibold text-workspace-ink">
                      {occ.ruleSnapshot?.title ?? historyRule?.title} · {occ.periodLabel}
                    </div>
                    <div className="text-workspace-muted mt-0.5 tabular-nums">
                      Hạn nộp: {formatShortDateVi(occ.due_date)}
                      {occ.completed_at
                        ? ` · Hoàn thành: ${new Date(occ.completed_at).toLocaleString("vi-VN")}`
                        : ""}
                    </div>
                  </div>
                  <span
                    className={`shrink-0 px-2 py-0.5 rounded-md font-semibold border ${
                      st === "completed"
                        ? "bg-green-50 text-green-700 border-green-200"
                        : st === "overdue"
                          ? "bg-red-50 text-red-700 border-red-200"
                          : st === "due_soon"
                            ? "bg-amber-50 text-amber-800 border-amber-200"
                            : "bg-blue-50 text-blue-700 border-blue-200"
                    }`}
                  >
                    {st === "completed"
                      ? "Hoàn thành"
                      : st === "overdue"
                        ? "Quá hạn"
                        : st === "due_soon"
                          ? "Sắp hạn"
                          : "Sắp tới"}
                  </span>
                </div>
              );
            })}
          </div>
        )}
      </Modal>
    </div>
  );
}
