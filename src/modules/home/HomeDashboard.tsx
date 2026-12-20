import {
  ArrowRight,
  FileSearch,
  FileText,
  FolderOpen,
  ShieldCheck,
  Table2,
} from "lucide-react";
import { Badge, ModuleBadge } from "@/components/ui/Badge";
import { Button } from "@/components/ui/Button";
import { RecentFilesList } from "@/modules/home/RecentFilesList";
import { useAppStore } from "@/store/useAppStore";
import type { ModuleType } from "@/types";

interface QuickCard {
  moduleType: ModuleType;
  title: string;
  description: string;
  icon: typeof FileText;
  iconStyle: string;
  actionLabel: string;
}

const QUICK_CARDS: QuickCard[] = [
  {
    moduleType: "docx",
    title: "Soạn thảo văn bản",
    description: "Trình bày A4 chuẩn Nghị định 30, hỗ trợ nhập/xuất tệp .docx.",
    icon: FileText,
    iconStyle: "bg-blue-50 text-blue-600",
    actionLabel: "Tạo văn bản mới",
  },
  {
    moduleType: "xlsx",
    title: "Bảng tính điện tử",
    description: "Quản lý số liệu nhiều sheet, công thức cơ bản, hỗ trợ .xlsx.",
    icon: Table2,
    iconStyle: "bg-emerald-50 text-emerald-600",
    actionLabel: "Tạo bảng tính mới",
  },
  {
    moduleType: "pdf",
    title: "Xem & xử lý PDF",
    description: "Đọc mượt offline, gộp, tách, xoay trang và chèn chữ ký.",
    icon: FileSearch,
    iconStyle: "bg-rose-50 text-rose-600",
    actionLabel: "Mở không gian PDF",
  },
];

export function HomeDashboard() {
  const templates = useAppStore((s) => s.templates);
  const openFromDisk = useAppStore((s) => s.openFromDisk);
  const createNewDocument = useAppStore((s) => s.createNewDocument);
  const setActiveView = useAppStore((s) => s.setActiveView);

  const highlightedTemplates = templates.filter((t) => t.moduleType === "docx").slice(0, 3);

  return (
    <div className="w-full max-w-6xl mx-auto px-6 py-6 flex flex-col gap-7">
      {/* Compact Hero Action Bar */}
      <section className="bg-white border border-workspace-border rounded-2xl p-6 shadow-card flex flex-col md:flex-row md:items-center justify-between gap-5">
        <div className="min-w-0">
          <div className="inline-flex items-center gap-1.5 text-[11px] font-semibold text-status-success bg-green-50 border border-green-200 px-2.5 py-0.5 rounded-full mb-2.5">
            <ShieldCheck className="w-3.5 h-3.5" />
            Hoạt động ngoại tuyến 100% · Dữ liệu lưu trên thiết bị
          </div>
          <h2 className="text-xl font-bold tracking-tight text-workspace-ink">
            Không gian làm việc VN-Office
          </h2>
          <p className="mt-1 text-sm text-workspace-muted max-w-xl">
            Mở tài liệu từ máy tính hoặc bắt đầu nhanh từ các biểu mẫu hành chính
            Việt Nam chuẩn Nghị định 30/2020/NĐ-CP.
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2.5 shrink-0">
          <Button
            variant="primary"
            size="lg"
            icon={<FolderOpen className="w-4 h-4" />}
            onClick={() => void openFromDisk()}
          >
            Mở tệp từ máy tính
          </Button>
          <Button
            variant="secondary"
            size="lg"
            onClick={() => setActiveView("templates")}
          >
            Kho mẫu nội bộ
          </Button>
        </div>
      </section>

      {/* 3 Quick-start Module Cards */}
      <section className="grid grid-cols-1 md:grid-cols-3 gap-4">
        {QUICK_CARDS.map((card) => {
          const Icon = card.icon;
          return (
            <button
              key={card.moduleType}
              type="button"
              onClick={() => createNewDocument(card.moduleType)}
              className="group text-left bg-white border border-workspace-border hover:border-blue-300 rounded-xl p-5 shadow-card transition-all duration-150 flex flex-col gap-3"
            >
              <div className="flex items-center justify-between w-full">
                <div
                  className={`w-10 h-10 rounded-xl flex items-center justify-center ${card.iconStyle}`}
                >
                  <Icon className="w-5 h-5" />
                </div>
                <ModuleBadge type={card.moduleType} />
              </div>
              <div>
                <h3 className="text-[15px] font-semibold text-workspace-ink group-hover:text-workspace-primary transition-colors">
                  {card.title}
                </h3>
                <p className="mt-1 text-xs text-workspace-muted leading-relaxed">
                  {card.description}
                </p>
              </div>
              <span className="mt-auto pt-1 inline-flex items-center gap-1.5 text-xs font-semibold text-workspace-primary">
                {card.actionLabel}
                <ArrowRight className="w-3.5 h-3.5 transition-transform group-hover:translate-x-0.5" />
              </span>
            </button>
          );
        })}
      </section>

      {/* Recent Files */}
      <RecentFilesList />

      {/* Highlighted ND30 Template Strip */}
      <section className="flex flex-col gap-3 pb-4">
        <div className="flex items-center justify-between">
          <div className="flex items-center gap-2">
            <h2 className="text-[15px] font-semibold text-workspace-ink">
              Mẫu hành chính nổi bật (NĐ30)
            </h2>
            <Badge variant="primary">Có sẵn offline</Badge>
          </div>
          <button
            type="button"
            onClick={() => setActiveView("templates")}
            className="inline-flex items-center gap-1 text-xs font-semibold text-workspace-primary hover:text-workspace-primary-hover"
          >
            Xem tất cả mẫu
            <ArrowRight className="w-3.5 h-3.5" />
          </button>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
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
    </div>
  );
}
