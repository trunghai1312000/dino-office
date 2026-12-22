import { useState } from "react";
import {
  Bot,
  CalendarClock,
  FileDown,
  FileSearch,
  FileText,
  FolderOpen,
  Plus,
  Printer,
  Save,
  Search,
  Table2,
  X,
} from "lucide-react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";
import { useAppStore } from "@/store/useAppStore";
import type { ModuleType, NavView } from "@/types";

const VIEW_HEADERS: Record<
  Exclude<NavView, ModuleType>,
  { title: string; subtitle: string }
> = {
  home: {
    title: "Trang chủ",
    subtitle: "Quản lý tài liệu mở gần đây và tạo mới nhanh",
  },
  reports: {
    title: "Lịch & Báo cáo",
    subtitle: "Theo dõi kỳ báo cáo định kỳ, hạn nộp và nhắc việc",
  },
  templates: {
    title: "Kho mẫu của tôi",
    subtitle: "Lưu và đặt tên các mẫu báo cáo, công văn của riêng bạn",
  },
  settings: {
    title: "Cài đặt hệ thống",
    subtitle: "Tùy chỉnh lưu trữ, sao lưu tự động và giao diện",
  },
};

function getModuleIcon(moduleType: ModuleType) {
  switch (moduleType) {
    case "docx":
      return <FileText className="w-3.5 h-3.5 text-blue-600 shrink-0" />;
    case "xlsx":
      return <Table2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />;
    case "pdf":
      return <FileSearch className="w-3.5 h-3.5 text-rose-600 shrink-0" />;
  }
}

interface TopbarProps {
  onOpenCommandPalette?: () => void;
}

export function Topbar({ onOpenCommandPalette }: TopbarProps) {
  const activeView = useAppStore((s) => s.activeView);
  const openTabs = useAppStore((s) => s.openTabs);
  const docxTabSummaries = useAppStore((s) => s.docxTabSummaries);
  const activeTabId = useAppStore((s) => s.activeTabId);
  const isSaving = useAppStore((s) => s.isSaving);
  const openFromDisk = useAppStore((s) => s.openFromDisk);
  const createNewDocument = useAppStore((s) => s.createNewDocument);
  const openReportsCreate = useAppStore((s) => s.openReportsCreate);
  const setActiveTab = useAppStore((s) => s.setActiveTab);
  const closeTab = useAppStore((s) => s.closeTab);
  const saveActiveTab = useAppStore((s) => s.saveActiveTab);
  const aiDrawerOpen = useAppStore((s) => s.aiDrawerOpen);
  const toggleAiDrawer = useAppStore((s) => s.toggleAiDrawer);
  const addToast = useAppStore((s) => s.addToast);

  const [showNewMenu, setShowNewMenu] = useState(false);
  const [pendingCloseTabId, setPendingCloseTabId] = useState<string | null>(null);

  const isModuleView =
    activeView === "docx" || activeView === "xlsx" || activeView === "pdf";
  const activeTab = openTabs.find((t) => t.id === activeTabId) ?? null;
  const pendingCloseTab =
    openTabs.find((t) => t.id === pendingCloseTabId) ?? null;

  const requestCloseTab = (tabId: string) => {
    const tab = openTabs.find((t) => t.id === tabId);
    if (!tab) return;
    if (tab.isDirty) {
      setPendingCloseTabId(tabId);
      return;
    }
    closeTab(tabId);
  };

  const handlePrint = () => {
    try {
      window.print();
    } catch {
      addToast("danger", "Không thể mở hộp thoại in");
    }
  };

  const handleExportPdf = () => {
    if (!activeTab) {
      addToast(
        "info",
        "Chưa có tài liệu để xuất",
        "Hãy mở hoặc tạo mới một tài liệu trước khi xuất PDF."
      );
      return;
    }
    if (activeTab.moduleType === "pdf") {
      void saveActiveTab(true);
      return;
    }
    if (activeTab.moduleType === "docx" || activeTab.moduleType === "xlsx") {
      addToast(
        "info",
        activeTab.moduleType === "docx"
          ? "Xuất PDF chuẩn A4"
          : "Xuất PDF bảng tính",
        "Chọn máy in 'Microsoft Print to PDF' trong hộp thoại In để lưu tệp PDF."
      );
      try {
        window.print();
      } catch {
        addToast("danger", "Không thể mở hộp thoại in");
      }
      return;
    }
  };

  if (!isModuleView) {
    const header = VIEW_HEADERS[activeView];
    return (
      <header className="no-print h-14 shrink-0 bg-white border-b border-workspace-border px-5 flex items-center justify-between gap-4">
        <div className="min-w-0">
          <h1 className="text-[15px] font-semibold text-workspace-ink truncate">
            {header.title}
          </h1>
          <p className="text-[11px] text-workspace-muted truncate">
            {header.subtitle}
          </p>
        </div>

        <div className="flex items-center gap-2 shrink-0">
          {onOpenCommandPalette && (
            <button
              type="button"
              onClick={onOpenCommandPalette}
              title="Tìm nhanh lệnh và tài liệu (Ctrl+Shift+K)"
              className="hidden sm:inline-flex items-center justify-between gap-4 min-w-[210px] lg:min-w-[280px] h-9 px-3 rounded-lg bg-slate-50 hover:bg-slate-100 border border-workspace-border text-xs text-workspace-muted hover:text-workspace-ink transition-colors"
            >
              <span className="inline-flex items-center gap-2 truncate">
                <Search className="w-3.5 h-3.5 shrink-0" />
                <span className="truncate">Tìm nhanh lệnh, tệp...</span>
              </span>
              <kbd className="text-[10px] font-semibold px-1.5 py-0.5 rounded bg-white border border-workspace-border text-workspace-muted shrink-0">
                Ctrl+K
              </kbd>
            </button>
          )}
          <Button
            variant="secondary"
            size="sm"
            icon={<FolderOpen className="w-3.5 h-3.5" />}
            onClick={() => void openFromDisk()}
          >
            Mở tệp
          </Button>

          <div className="relative">
            <Button
              variant="primary"
              size="sm"
              icon={<Plus className="w-3.5 h-3.5" />}
              onClick={() => setShowNewMenu((v) => !v)}
            >
              Tạo mới
            </Button>
            {showNewMenu && (
              <>
                <div
                  className="fixed inset-0 z-30"
                  onClick={() => setShowNewMenu(false)}
                />
                <div className="absolute right-0 mt-1.5 w-52 z-40 bg-white border border-workspace-border rounded-lg shadow-lg py-1">
                  <button
                    type="button"
                    onClick={() => {
                      setShowNewMenu(false);
                      createNewDocument("docx");
                    }}
                    className="w-full px-3 py-2 text-left text-xs font-medium text-workspace-ink hover:bg-slate-50 flex items-center gap-2.5"
                  >
                    <FileText className="w-4 h-4 text-blue-600" />
                    Văn bản mới (.docx)
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setShowNewMenu(false);
                      createNewDocument("xlsx");
                    }}
                    className="w-full px-3 py-2 text-left text-xs font-medium text-workspace-ink hover:bg-slate-50 flex items-center gap-2.5"
                  >
                    <Table2 className="w-4 h-4 text-emerald-600" />
                    Bảng tính mới (.xlsx)
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setShowNewMenu(false);
                      openReportsCreate();
                    }}
                    className="w-full px-3 py-2 text-left text-xs font-medium text-workspace-ink hover:bg-slate-50 flex items-center gap-2.5"
                  >
                    <CalendarClock className="w-4 h-4 text-amber-600" />
                    Lịch báo cáo
                  </button>
                </div>
              </>
            )}
          </div>
        </div>
      </header>
    );
  }

  // Single-row Contextual Topbar for document modules (no multi-tier Ribbon)
  return (
    <header className="no-print h-14 shrink-0 bg-white border-b border-workspace-border px-3 flex items-center justify-between gap-3">
      {/* Left: open tabs + save status */}
      <div className="flex items-center gap-1.5 min-w-0 flex-1 overflow-x-auto">
        {openTabs.length > 0 ? (
          openTabs.map((tab) => {
            const isTabActive = tab.id === activeTabId;
            return (
              <div
                key={tab.id}
                onClick={() => setActiveTab(tab.id)}
                role="tab"
                aria-selected={isTabActive}
                className={`group flex items-center gap-1.5 h-8 pl-2.5 pr-1.5 rounded-lg border text-xs cursor-pointer transition-colors max-w-[190px] shrink-0 ${
                  isTabActive
                    ? "bg-blue-50/70 border-blue-200 text-workspace-ink font-semibold"
                    : "bg-slate-50/70 border-transparent text-workspace-muted hover:bg-slate-100 hover:text-workspace-ink"
                }`}
              >
                {getModuleIcon(tab.moduleType)}
                <span className="truncate">{tab.title}</span>
                {tab.isDirty && (
                  <span
                    className="w-1.5 h-1.5 rounded-full bg-status-warning shrink-0"
                    title="Chưa lưu"
                  />
                )}
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    requestCloseTab(tab.id);
                  }}
                  aria-label={`Đóng ${tab.title}`}
                  className="p-0.5 rounded text-slate-400 hover:text-workspace-ink hover:bg-slate-200/70 shrink-0"
                >
                  <X className="w-3 h-3" />
                </button>
              </div>
            );
          })
        ) : (
          <div className="flex items-center gap-2 px-2 text-xs text-workspace-muted">
            {getModuleIcon(activeView)}
            <span className="font-medium">
              {activeView === "docx"
                ? "Soạn thảo văn bản (DOCX)"
                : activeView === "xlsx"
                  ? "Bảng tính (XLSX)"
                  : "Xem & xử lý tài liệu (PDF)"}
            </span>
          </div>
        )}

        <button
          type="button"
          onClick={() => createNewDocument(activeView)}
          title="Tạo tab mới trong module này"
          aria-label="Tạo tab mới"
          className="h-7 w-7 shrink-0 rounded-md flex items-center justify-center text-slate-400 hover:text-workspace-ink hover:bg-slate-100 transition-colors"
        >
          <Plus className="w-4 h-4" />
        </button>
      </div>

      {/* Center: compact single-row contextual status / quick tools */}
      <div className="hidden lg:flex items-center gap-1.5 px-2.5 h-8 rounded-lg bg-slate-50 border border-workspace-border text-[11px] text-workspace-muted shrink-0">
        {activeView === "docx" && (() => {
          const summary = activeTab ? docxTabSummaries[activeTab.id] : undefined;
          if (!summary) {
            return (
              <span className="font-medium text-workspace-ink">
                Soạn thảo văn bản
              </span>
            );
          }
          const orient = summary.orientation === "landscape" ? "Ngang" : "Dọc";
          const m = summary.margins;
          return (
            <span className="font-medium text-workspace-ink tabular-nums">
              {summary.paperSize} {orient} · Lề {m.top}/{m.bottom}/{m.left}/{m.right} mm
            </span>
          );
        })()}
        {activeView === "xlsx" && (
          <span className="font-medium text-workspace-ink">
            Bảng tính
          </span>
        )}
        {activeView === "pdf" && (
          <span className="font-medium text-workspace-ink">
            Tài liệu PDF
          </span>
        )}
      </div>

      {/* Right: save status + primary actions */}
      <div className="flex items-center gap-2 shrink-0">
        {activeTab && (
          <span
            className={`hidden sm:inline-flex items-center gap-1.5 text-[11px] font-medium px-2 py-1 rounded-md ${
              activeTab.isDirty
                ? "text-amber-700 bg-amber-50"
                : "text-green-700 bg-green-50"
            }`}
          >
            <span
              className={`w-1.5 h-1.5 rounded-full ${
                activeTab.isDirty ? "bg-status-warning" : "bg-status-success"
              }`}
            />
            {activeTab.isDirty ? "Chưa lưu" : "Đã lưu"}
          </span>
        )}

        <Button
          variant="primary"
          size="sm"
          icon={<Save className="w-3.5 h-3.5" />}
          disabled={!activeTab || isSaving}
          onClick={() => void saveActiveTab(false)}
          title="Lưu tài liệu (Ctrl+S)"
        >
          {isSaving ? "Đang lưu..." : "Lưu"}
        </Button>

        {(activeView === "docx" || activeView === "xlsx") && (
          <Button
            variant="ghost"
            size="sm"
            disabled={!activeTab || isSaving}
            onClick={() => void saveActiveTab(true)}
            title="Lưu thành tệp mới..."
          >
            <span className="hidden xl:inline">Lưu thành...</span>
          </Button>
        )}

        <Button
          variant="secondary"
          size="sm"
          icon={<FileDown className="w-3.5 h-3.5" />}
          onClick={handleExportPdf}
          disabled={activeView === "pdf" && (!activeTab || isSaving)}
        >
          {activeView === "pdf" ? "Lưu bản sao..." : "Xuất PDF"}
        </Button>

        <Button
          variant={aiDrawerOpen ? "primary" : "ghost"}
          size="sm"
          icon={<Bot className="w-3.5 h-3.5" />}
          onClick={toggleAiDrawer}
          title="Trợ lý AI (Sắp ra mắt)"
        >
          <span className="hidden lg:inline">Trợ lý AI</span>
        </Button>

        <Button
          variant="ghost"
          size="sm"
          icon={<Printer className="w-3.5 h-3.5" />}
          onClick={handlePrint}
          title="In (Ctrl+P)"
          aria-label="In tài liệu"
        >
          <span className="hidden xl:inline">In</span>
        </Button>
      </div>

      <Modal
        open={Boolean(pendingCloseTab)}
        title="Tài liệu chưa được lưu"
        description={
          pendingCloseTab
            ? `Tệp "${pendingCloseTab.title}" có thay đổi chưa lưu. Bạn muốn lưu trước khi đóng?`
            : undefined
        }
        onClose={() => setPendingCloseTabId(null)}
        footer={
          <>
            <Button
              variant="ghost"
              size="sm"
              onClick={() => setPendingCloseTabId(null)}
            >
              Hủy
            </Button>
            <Button
              variant="danger"
              size="sm"
              onClick={() => {
                if (pendingCloseTab) closeTab(pendingCloseTab.id);
                setPendingCloseTabId(null);
              }}
            >
              Đóng không lưu
            </Button>
            <Button
              variant="primary"
              size="sm"
              onClick={async () => {
                if (!pendingCloseTab) return;
                setActiveTab(pendingCloseTab.id);
                await saveActiveTab(false);
                // Cancelling Save As or a failed save must leave the draft open.
                const saved = useAppStore.getState().openTabs.find((tab) => tab.id === pendingCloseTab.id);
                if (saved && !saved.isDirty) closeTab(saved.id);
                setPendingCloseTabId(null);
              }}
            >
              Lưu và đóng
            </Button>
          </>
        }
      />
    </header>
  );
}
