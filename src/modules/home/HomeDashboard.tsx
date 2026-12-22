import {
  ArrowRight,
  FileSearch,
  FileText,
  FolderOpen,
  Table2,
} from "lucide-react";
import { ModuleBadge } from "@/components/ui/Badge";
import { Button } from "@/components/ui/Button";
import { HomeClockWidget } from "@/components/ui/HomeClockWidget";
import { SpotlightCard, type SpotlightColor } from "@/components/ui/SpotlightCard";
import { HeroThemeArtwork } from "@/components/ui/ThemeArtwork";
import { RecentFilesList } from "@/modules/home/RecentFilesList";
import { UpcomingReportsWidget } from "@/modules/reports/UpcomingReportsWidget";
import { useAppStore } from "@/store/useAppStore";
import type { ModuleType } from "@/types";

interface QuickCard {
  moduleType: ModuleType;
  title: string;
  description: string;
  icon: typeof FileText;
  iconStyle: string;
  glowColor: SpotlightColor;
  actionLabel: string;
}

const QUICK_CARDS: QuickCard[] = [
  {
    moduleType: "docx",
    title: "Soạn thảo văn bản",
    description: "Trình bày văn bản chuyên nghiệp, hỗ trợ nhập/xuất tệp .docx.",
    icon: FileText,
    iconStyle: "bg-blue-50 text-blue-600",
    glowColor: "blue",
    actionLabel: "Tạo văn bản mới",
  },
  {
    moduleType: "xlsx",
    title: "Bảng tính điện tử",
    description: "Quản lý số liệu nhiều sheet, công thức cơ bản, hỗ trợ .xlsx.",
    icon: Table2,
    iconStyle: "bg-emerald-50 text-emerald-600",
    glowColor: "emerald",
    actionLabel: "Tạo bảng tính mới",
  },
  {
    moduleType: "pdf",
    title: "Xem & xử lý PDF",
    description: "Đọc tài liệu, chú thích, gộp, tách, xoay trang, ký tên và chuyển đổi Word/Excel.",
    icon: FileSearch,
    iconStyle: "bg-rose-50 text-rose-600",
    glowColor: "rose",
    actionLabel: "Mở không gian PDF",
  },
];

export function HomeDashboard() {
  const templates = useAppStore((s) => s.templates);
  const recentFilesCount = useAppStore((s) => s.recentFiles.length);
  const overdueCount = useAppStore((s) => s.reportsOverview.overdueCount);
  const dueSoonCount = useAppStore((s) => s.reportsOverview.dueSoonCount);
  const dueSoonTotal = overdueCount + dueSoonCount;
  const visualTheme = useAppStore((s) => s.visualTheme);
  const openFromDisk = useAppStore((s) => s.openFromDisk);
  const createNewDocument = useAppStore((s) => s.createNewDocument);
  const setActiveView = useAppStore((s) => s.setActiveView);

  const highlightedTemplates = templates.filter((t) => t.moduleType === "docx").slice(0, 4);

  return (
    <div className="w-full px-5 xl:px-6 2xl:px-8 py-4 xl:py-5 flex flex-col gap-4 xl:gap-5">
      {/* Compact-friendly Full-Width Hero Banner (fits above fold on 1366x768) */}
      <section
        className={`group/hero relative overflow-hidden bg-white border border-workspace-border rounded-2xl p-5 2xl:p-7 shadow-card flex flex-col lg:flex-row lg:items-center justify-between gap-4 2xl:gap-6 ${
          visualTheme === "vn"
            ? "bg-gradient-to-br from-white via-white to-amber-50/40 dark:from-[#131c2e] dark:via-[#131c2e] dark:to-[#1d2538]"
            : ""
        }`}
      >
        <HeroThemeArtwork visualTheme={visualTheme} />

        <div className="relative z-10 min-w-0 flex-1 flex flex-col gap-3">
          <div>
            <h2 className="text-xl xl:text-2xl 2xl:text-[28px] font-bold tracking-tight text-workspace-ink leading-tight">
              Chào mừng đến với VN-Office
            </h2>
            <p className="mt-1 text-xs xl:text-sm text-workspace-muted max-w-2xl leading-relaxed">
              Mở tài liệu từ máy tính hoặc bắt đầu nhanh từ các mẫu báo cáo của
              riêng bạn trong mục Kho mẫu của tôi.
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <Button
              variant="secondary"
              size="md"
              icon={<FolderOpen className="w-4 h-4" />}
              onClick={() => void openFromDisk()}
            >
              Mở tệp từ máy tính
            </Button>
            <Button
              variant="secondary"
              size="md"
              onClick={() => setActiveView("templates")}
            >
              Kho mẫu của tôi
            </Button>
          </div>

          <div className="flex flex-wrap items-center gap-2 text-xs text-workspace-muted">
            <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full bg-slate-100 border border-workspace-border">
              <strong className="font-semibold text-workspace-ink tabular-nums">
                {recentFilesCount}
              </strong>
              tệp gần đây
            </span>
            <span className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full bg-slate-100 border border-workspace-border">
              <strong className="font-semibold text-workspace-ink tabular-nums">
                {templates.length}
              </strong>
              mẫu của tôi
            </span>
            <button
              type="button"
              onClick={() => setActiveView("reports")}
              className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full border transition-colors ${
                dueSoonTotal > 0
                  ? overdueCount > 0
                    ? "bg-red-50 border-red-200 text-red-700 hover:opacity-90"
                    : "bg-amber-50 border-amber-200 text-amber-800 hover:opacity-90"
                  : "bg-slate-100 border-workspace-border text-workspace-muted hover:text-workspace-ink"
              }`}
            >
              <strong className="font-semibold tabular-nums text-current">
                {dueSoonTotal}
              </strong>
              kỳ sắp hạn
            </button>
          </div>
        </div>

        <HomeClockWidget visualTheme={visualTheme} />
      </section>

      {/* 3 Quick-start Module Cards (compact height for 1366x768) */}
      <section className="grid grid-cols-1 md:grid-cols-3 gap-3.5 xl:gap-4">
        {QUICK_CARDS.map((card) => {
          const Icon = card.icon;
          return (
            <SpotlightCard
              key={card.moduleType}
              glowColor={card.glowColor}
              onClick={() => createNewDocument(card.moduleType)}
              className="p-4 2xl:p-5 gap-2.5 hover:border-blue-300"
            >
              <div className="flex items-center justify-between w-full">
                <div
                  className={`w-9 h-9 rounded-lg flex items-center justify-center ${card.iconStyle}`}
                >
                  <Icon className="w-[18px] h-[18px]" />
                </div>
                <ModuleBadge type={card.moduleType} />
              </div>
              <div>
                <h3 className="text-sm 2xl:text-[15px] font-semibold text-workspace-ink group-hover:text-workspace-primary transition-colors">
                  {card.title}
                </h3>
                <p className="mt-1 text-xs text-workspace-muted leading-relaxed line-clamp-2">
                  {card.description}
                </p>
              </div>
              <span className="mt-auto pt-0.5 inline-flex items-center gap-1.5 text-xs font-semibold text-workspace-primary">
                {card.actionLabel}
                <ArrowRight className="w-3.5 h-3.5 transition-transform group-hover:translate-x-0.5" />
              </span>
            </SpotlightCard>
          );
        })}
      </section>

      {/* Bottom Row: Recent Files (left) + Upcoming Reports Widget (right) */}
      <div className="grid grid-cols-1 xl:grid-cols-[minmax(0,1fr)_340px] gap-5 items-start">
        <RecentFilesList />
        <UpcomingReportsWidget />
      </div>

      {/* User Templates Strip */}
      {highlightedTemplates.length > 0 && (
        <section className="flex flex-col gap-3 pb-4">
          <div className="flex items-center justify-between">
            <h2 className="text-[15px] font-semibold text-workspace-ink">
              Mẫu của tôi
            </h2>
            <button
              type="button"
              onClick={() => setActiveView("templates")}
              className="inline-flex items-center gap-1 text-xs font-semibold text-workspace-primary hover:text-workspace-primary-hover"
            >
              Xem tất cả mẫu
              <ArrowRight className="w-3.5 h-3.5" />
            </button>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-4 gap-4">
            {highlightedTemplates.map((tpl) => (
              <div
                key={tpl.id}
                className="bg-white border border-workspace-border rounded-xl p-4 shadow-card flex flex-col gap-2.5 hover:border-blue-200 transition-colors"
              >
                <div className="flex items-center justify-between gap-2">
                  <span className="text-[11px] font-medium text-workspace-muted">
                    {tpl.category}
                  </span>
                  <ModuleBadge type={tpl.moduleType} />
                </div>
                <h3 className="text-sm font-semibold text-workspace-ink">
                  {tpl.title}
                </h3>
                <p className="text-xs text-workspace-muted leading-relaxed flex-1">
                  {tpl.description}
                </p>
                <Button
                  variant="secondary"
                  size="sm"
                  className="w-full mt-1"
                  onClick={() => createNewDocument(tpl.moduleType, tpl)}
                >
                  Sử dụng mẫu
                </Button>
              </div>
            ))}
          </div>
        </section>
      )}
    </div>
  );
}
