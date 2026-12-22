import { useMemo, useState } from "react";
import { AlertTriangle, BarChart3, CheckCircle2, Layers, ListChecks } from "lucide-react";
import { ActivityRings } from "@/components/sen/activity-rings";
import { EmptyState } from "@/components/ui/EmptyState";
import { useAppStore } from "@/store/useAppStore";
import {
  computeReportStats,
  type StatsPeriod,
} from "@/modules/reports/reportDateUtils";
import type { ReportsSnapshot } from "@/modules/reports/types";

interface ReportStatsTabProps {
  snapshot: ReportsSnapshot;
}

const DONUT_SEGMENTS = [
  { key: "completed", label: "Hoàn thành", color: "#22c55e" },
  { key: "overdue", label: "Quá hạn", color: "#ef4444" },
  { key: "due_soon", label: "Sắp hạn", color: "#f59e0b" },
  { key: "upcoming", label: "Sắp tới", color: "#3b82f6" },
] as const;

export function ReportStatsTab({ snapshot }: ReportStatsTabProps) {
  const [period, setPeriod] = useState<StatsPeriod>("year");
  const visualTheme = useAppStore((s) => s.visualTheme);

  const stats = useMemo(
    () => computeReportStats(snapshot, period),
    [snapshot, period]
  );

  const donutData = useMemo(() => {
    const total = stats.totalOccurrences;
    const r = 54;
    const c = 2 * Math.PI * r;
    let offset = 0;
    const arcs = DONUT_SEGMENTS.map((seg) => {
      const value = stats.statusCounts[seg.key];
      const frac = total > 0 ? value / total : 0;
      const len = frac * c;
      const arc = { ...seg, value, dasharray: `${len} ${c - len}`, dashoffset: -offset };
      offset += len;
      return arc;
    });
    return { total, r, c, arcs };
  }, [stats]);

  const maxMonthTotal = useMemo(
    () =>
      Math.max(
        1,
        ...stats.monthlySeries.map((m) => m.completed + m.overdue + m.open)
      ),
    [stats.monthlySeries]
  );

  if (snapshot.rules.length === 0 && snapshot.occurrences.length === 0) {
    return (
      <EmptyState
        className="min-h-[340px]"
        icon={<BarChart3 className="w-6 h-6" />}
        title="Chưa có dữ liệu thống kê"
        description="Hãy tạo đầu mục báo cáo định kỳ để theo dõi KPI, biểu đồ trạng thái và danh sách báo cáo thường trễ."
      />
    );
  }

  return (
    <div className="flex flex-col gap-5 pb-6">
      {/* Period selector */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="inline-flex rounded-xl bg-slate-100 p-1 border border-workspace-border">
          {(
            [
              { id: "month", label: "Tháng này" },
              { id: "quarter", label: "Quý này" },
              { id: "year", label: "Năm nay" },
            ] as const
          ).map((opt) => (
            <button
              key={opt.id}
              type="button"
              onClick={() => setPeriod(opt.id)}
              className={`h-8 px-3 rounded-lg text-xs font-medium transition-colors ${
                period === opt.id
                  ? "bg-white text-workspace-primary shadow-sm font-semibold"
                  : "text-workspace-muted hover:text-workspace-ink"
              }`}
            >
              {opt.label}
            </button>
          ))}
        </div>

        <span className="text-xs text-workspace-muted tabular-nums">
          Năm {new Date().getFullYear()}
        </span>
      </div>

      {/* 4 KPI cards */}
      <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4">
        <div className="bg-white border border-workspace-border rounded-xl p-4 shadow-card flex items-start justify-between gap-3">
          <div>
            <p className="text-xs font-medium text-workspace-muted">
              Đầu mục theo dõi
            </p>
            <p className="mt-1.5 text-2xl font-bold text-workspace-ink tabular-nums">
              {stats.activeRulesCount}
            </p>
          </div>
          <span className="w-9 h-9 rounded-lg bg-blue-50 text-blue-600 flex items-center justify-center shrink-0">
            <ListChecks className="w-4 h-4" />
          </span>
        </div>

        <div className="bg-white border border-workspace-border rounded-xl p-4 shadow-card flex items-start justify-between gap-3">
          <div>
            <p className="text-xs font-medium text-workspace-muted">
              Tổng số kỳ
            </p>
            <p className="mt-1.5 text-2xl font-bold text-workspace-ink tabular-nums">
              {stats.totalOccurrences}
            </p>
          </div>
          <span className="w-9 h-9 rounded-lg bg-slate-100 text-workspace-ink flex items-center justify-center shrink-0">
            <Layers className="w-4 h-4" />
          </span>
        </div>

        <div className="bg-white border border-workspace-border rounded-xl p-4 shadow-card flex items-start justify-between gap-3">
          <div>
            <p className="text-xs font-medium text-workspace-muted">
              Hoàn thành &amp; đúng hạn
            </p>
            <p className="mt-1.5 text-2xl font-bold text-workspace-ink tabular-nums">
              {stats.completedCount}{" "}
              <span className="text-sm font-semibold text-emerald-600">
                ({stats.onTimeRate}%)
              </span>
            </p>
          </div>
          <span className="w-9 h-9 rounded-lg bg-emerald-50 text-emerald-600 flex items-center justify-center shrink-0">
            <CheckCircle2 className="w-4 h-4" />
          </span>
        </div>

        <div className="bg-white border border-workspace-border rounded-xl p-4 shadow-card flex items-start justify-between gap-3">
          <div>
            <p className="text-xs font-medium text-workspace-muted">
              Cần xử lý gấp
            </p>
            <p className="mt-1.5 text-2xl font-bold text-status-danger tabular-nums">
              {stats.urgentCount}
            </p>
          </div>
          <span className="w-9 h-9 rounded-lg bg-red-50 text-red-600 flex items-center justify-center shrink-0">
            <AlertTriangle className="w-4 h-4" />
          </span>
        </div>
      </div>

      {/* 3 Lightweight SVG Charts */}
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
        {/* Chart 1: Donut trạng thái (or ActivityRings accent in VN theme) */}
        <section className="bg-white border border-workspace-border rounded-xl p-5 shadow-card flex flex-col gap-4">
          <h3 className="text-sm font-semibold text-workspace-ink">
            Trạng thái các kỳ báo cáo
          </h3>
          <div className="flex flex-wrap items-center justify-around gap-6 py-2">
            {visualTheme === "vn" ? (
              <ActivityRings
                size={156}
                thickness={15}
                gap={5}
                legend={true}
                inView={false}
                rings={[
                  {
                    label: "Hoàn thành",
                    value: stats.statusCounts.completed,
                    max: Math.max(1, stats.totalOccurrences),
                    color: ["#16a34a", "#4ade80"],
                  },
                  {
                    label: "Sắp hạn",
                    value: stats.statusCounts.due_soon,
                    max: Math.max(1, stats.totalOccurrences),
                    color: ["#d97706", "#fbbf24"],
                  },
                  {
                    label: "Quá hạn",
                    value: stats.statusCounts.overdue,
                    max: Math.max(1, stats.totalOccurrences),
                    color: ["#dc2626", "#f87171"],
                  },
                ]}
              >
                <div className="text-center leading-tight">
                  <div className="text-xl font-bold tabular-nums text-workspace-ink">
                    {stats.totalOccurrences}
                  </div>
                  <div className="text-[10px] text-workspace-muted">kỳ</div>
                </div>
              </ActivityRings>
            ) : (
              <>
                <svg width="144" height="144" viewBox="0 0 144 144" role="img" aria-label="Biểu đồ tròn trạng thái">
                  <circle
                    cx="72"
                    cy="72"
                    r={donutData.r}
                    fill="none"
                    stroke="currentColor"
                    strokeOpacity="0.12"
                    strokeWidth="18"
                  />
                  <g transform="rotate(-90 72 72)">
                    {donutData.arcs.map(
                      (arc) =>
                        arc.value > 0 && (
                          <circle
                            key={arc.key}
                            cx="72"
                            cy="72"
                            r={donutData.r}
                            fill="none"
                            stroke={arc.color}
                            strokeWidth="18"
                            strokeDasharray={arc.dasharray}
                            strokeDashoffset={arc.dashoffset}
                          />
                        )
                    )}
                  </g>
                  <text
                    x="72"
                    y="69"
                    textAnchor="middle"
                    className="fill-current text-workspace-ink"
                    fontSize="22"
                    fontWeight="700"
                  >
                    {donutData.total}
                  </text>
                  <text
                    x="72"
                    y="87"
                    textAnchor="middle"
                    className="fill-current text-workspace-muted"
                    fontSize="11"
                  >
                    tổng kỳ
                  </text>
                </svg>

                <div className="flex flex-col gap-2 text-xs min-w-[140px]">
                  {donutData.arcs.map((arc) => (
                    <div key={arc.key} className="flex items-center justify-between gap-4">
                      <span className="inline-flex items-center gap-2 text-workspace-muted">
                        <span
                          className="w-2.5 h-2.5 rounded-full"
                          style={{ backgroundColor: arc.color }}
                        />
                        {arc.label}
                      </span>
                      <span className="font-semibold text-workspace-ink tabular-nums">
                        {arc.value}
                      </span>
                    </div>
                  ))}
                </div>
              </>
            )}
          </div>
        </section>

        {/* Chart 3: Horizontal bars by Category */}
        <section className="bg-white border border-workspace-border rounded-xl p-5 shadow-card flex flex-col gap-4">
          <h3 className="text-sm font-semibold text-workspace-ink">
            Số kỳ theo loại báo cáo
          </h3>
          {stats.categorySeries.length === 0 ? (
            <p className="text-xs text-workspace-muted py-6 text-center">
              Không có kỳ nào trong khoảng thời gian đã chọn.
            </p>
          ) : (
            <div className="flex flex-col gap-3">
              {stats.categorySeries.map((cat) => {
                const maxCat = Math.max(1, stats.categorySeries[0].total);
                const widthPct = Math.round((cat.total / maxCat) * 100);
                return (
                  <div key={cat.categoryId} className="flex flex-col gap-1">
                    <div className="flex items-center justify-between text-xs gap-2">
                      <span className="inline-flex items-center gap-2 font-medium text-workspace-ink truncate">
                        <span
                          className="w-2.5 h-2.5 rounded-full shrink-0"
                          style={{ backgroundColor: cat.color }}
                        />
                        {cat.name}
                      </span>
                      <span className="text-workspace-muted tabular-nums shrink-0">
                        {cat.completed}/{cat.total} xong
                      </span>
                    </div>
                    <div className="h-2.5 w-full rounded-full bg-slate-100 overflow-hidden">
                      <div
                        className="h-full rounded-full transition-all duration-300"
                        style={{
                          width: `${widthPct}%`,
                          backgroundColor: cat.color,
                        }}
                      />
                    </div>
                  </div>
                );
              })}
            </div>
          )}
        </section>
      </div>

      {/* Chart 2: Stacked 12-month bars */}
      <section className="bg-white border border-workspace-border rounded-xl p-5 shadow-card flex flex-col gap-4">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <h3 className="text-sm font-semibold text-workspace-ink">
            Phân bổ kỳ báo cáo theo 12 tháng ({new Date().getFullYear()})
          </h3>
          <div className="flex items-center gap-3 text-[11px] text-workspace-muted">
            <span className="inline-flex items-center gap-1.5">
              <span className="w-2.5 h-2.5 rounded-sm bg-emerald-500" />
              Hoàn thành
            </span>
            <span className="inline-flex items-center gap-1.5">
              <span className="w-2.5 h-2.5 rounded-sm bg-red-500" />
              Quá hạn
            </span>
            <span className="inline-flex items-center gap-1.5">
              <span className="w-2.5 h-2.5 rounded-sm bg-blue-500" />
              Chưa tới hạn
            </span>
          </div>
        </div>

        <svg
          viewBox="0 0 600 180"
          className="w-full h-44"
          role="img"
          aria-label="Biểu đồ cột chồng 12 tháng"
        >
          {[0, 0.5, 1].map((t) => {
            const y = 140 - t * 120;
            return (
              <line
                key={t}
                x1="12"
                x2="588"
                y1={y}
                y2={y}
                stroke="currentColor"
                strokeOpacity="0.1"
                strokeDasharray={t > 0 ? "3 4" : undefined}
              />
            );
          })}
          {stats.monthlySeries.map((m, idx) => {
            const slot = 576 / 12;
            const bw = 28;
            const x = 12 + idx * slot + (slot - bw) / 2;
            const hComp = (m.completed / maxMonthTotal) * 120;
            const hOver = (m.overdue / maxMonthTotal) * 120;
            const hOpen = (m.open / maxMonthTotal) * 120;
            const yComp = 140 - hComp;
            const yOver = yComp - hOver;
            const yOpen = yOver - hOpen;
            return (
              <g key={m.month}>
                {hComp > 0 && (
                  <rect x={x} y={yComp} width={bw} height={hComp} rx="2" fill="#22c55e" />
                )}
                {hOver > 0 && (
                  <rect x={x} y={yOver} width={bw} height={hOver} rx="2" fill="#ef4444" />
                )}
                {hOpen > 0 && (
                  <rect x={x} y={yOpen} width={bw} height={hOpen} rx="2" fill="#3b82f6" />
                )}
                <text
                  x={x + bw / 2}
                  y="162"
                  textAnchor="middle"
                  fontSize="11"
                  className="fill-current text-workspace-muted"
                >
                  {m.label}
                </text>
              </g>
            );
          })}
        </svg>
      </section>

      {/* Late rules table */}
      <section className="bg-white border border-workspace-border rounded-xl overflow-hidden shadow-card">
        <div className="px-5 py-3.5 border-b border-slate-100">
          <h3 className="text-sm font-semibold text-workspace-ink">
            Đầu mục thường trễ
          </h3>
        </div>
        {stats.lateRules.length === 0 ? (
          <p className="px-5 py-6 text-center text-xs text-workspace-muted">
            Chưa ghi nhận đầu mục nào bị trễ hạn trong kỳ này.
          </p>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full text-left text-xs">
              <thead className="bg-slate-50 border-b border-workspace-border text-workspace-muted">
                <tr>
                  <th className="px-5 py-2.5 font-semibold">Đầu mục</th>
                  <th className="px-4 py-2.5 font-semibold">Loại</th>
                  <th className="px-4 py-2.5 font-semibold text-right">Số kỳ trễ</th>
                  <th className="px-4 py-2.5 font-semibold text-right">Tổng kỳ</th>
                  <th className="px-5 py-2.5 font-semibold text-right">Đúng hạn</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {stats.lateRules.map((row) => (
                  <tr key={row.ruleId} className="hover:bg-slate-50">
                    <td className="px-5 py-3 font-medium text-workspace-ink">
                      {row.title}
                    </td>
                    <td className="px-4 py-3 text-workspace-muted">
                      <span className="inline-flex items-center gap-1.5">
                        <span
                          className="w-2 h-2 rounded-full"
                          style={{ backgroundColor: row.categoryColor }}
                        />
                        {row.categoryName}
                      </span>
                    </td>
                    <td className="px-4 py-3 text-right font-semibold text-status-danger tabular-nums">
                      {row.lateCount}
                    </td>
                    <td className="px-4 py-3 text-right text-workspace-muted tabular-nums">
                      {row.totalCount}
                    </td>
                    <td className="px-5 py-3 text-right font-semibold text-workspace-ink tabular-nums">
                      {row.onTimeRate}%
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </section>
    </div>
  );
}
