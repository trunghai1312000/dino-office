import { useMemo, useState } from "react";
import {
  AlertTriangle,
  FileSearch,
  FileText,
  FolderOpen,
  Pin,
  RefreshCw,
  Search,
  Table2,
  Trash2,
} from "lucide-react";
import { ModuleBadge } from "@/components/ui/Badge";
import { Button } from "@/components/ui/Button";
import { EmptyState } from "@/components/ui/EmptyState";
import { Modal } from "@/components/ui/Modal";
import {
  formatFileSize,
  formatRelativeTimeVi,
  getDirectoryFromPath,
} from "@/services/fileService";
import { useAppStore } from "@/store/useAppStore";
import type { ModuleType, RecentFile } from "@/types";

type FilterType = "all" | ModuleType;

const FILTER_OPTIONS: { id: FilterType; label: string }[] = [
  { id: "all", label: "Tất cả" },
  { id: "docx", label: "DOCX" },
  { id: "xlsx", label: "XLSX" },
  { id: "pdf", label: "PDF" },
];

function FileIcon({ fileType, exists }: { fileType: ModuleType; exists: boolean }) {
  const baseClass = "w-9 h-9 rounded-lg flex items-center justify-center shrink-0";
  if (!exists) {
    return (
      <div className={`${baseClass} bg-amber-50 text-status-warning`}>
        <AlertTriangle className="w-4 h-4" />
      </div>
    );
  }
  switch (fileType) {
    case "docx":
      return (
        <div className={`${baseClass} bg-blue-50 text-blue-600`}>
          <FileText className="w-4 h-4" />
        </div>
      );
    case "xlsx":
      return (
        <div className={`${baseClass} bg-emerald-50 text-emerald-600`}>
          <Table2 className="w-4 h-4" />
        </div>
      );
    case "pdf":
      return (
        <div className={`${baseClass} bg-rose-50 text-rose-600`}>
          <FileSearch className="w-4 h-4" />
        </div>
      );
  }
}

export function RecentFilesList() {
  const recentFiles = useAppStore((s) => s.recentFiles);
  const isLoadingRecent = useAppStore((s) => s.isLoadingRecent);
  const openFromDisk = useAppStore((s) => s.openFromDisk);
  const openRecentFile = useAppStore((s) => s.openRecentFile);
  const removeRecentFile = useAppStore((s) => s.removeRecentFile);
  const togglePinRecentFile = useAppStore((s) => s.togglePinRecentFile);
  const clearRecentFiles = useAppStore((s) => s.clearRecentFiles);
  const refreshRecentFiles = useAppStore((s) => s.refreshRecentFiles);

  const [query, setQuery] = useState("");
  const [filter, setFilter] = useState<FilterType>("all");
  const [confirmClearOpen, setConfirmClearOpen] = useState(false);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    return recentFiles.filter((file) => {
      if (filter !== "all" && file.fileType !== filter) return false;
      if (!q) return true;
      return (
        file.name.toLowerCase().includes(q) ||
        file.path.toLowerCase().includes(q)
      );
    });
  }, [recentFiles, filter, query]);

  const handleOpen = (file: RecentFile) => {
    void openRecentFile(file);
  };

  return (
    <section className="flex flex-col gap-3">
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex items-center gap-2">
          <h2 className="text-[15px] font-semibold text-workspace-ink">
            Tài liệu mở gần đây
          </h2>
          <span className="text-xs font-medium text-workspace-muted bg-slate-200/70 px-2 py-0.5 rounded-full">
            {recentFiles.length}
          </span>
        </div>

        <div className="flex flex-wrap items-center gap-2">
          {/* Search input */}
          <div className="relative">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder="Tìm tên tệp hoặc đường dẫn..."
              className="h-8 w-56 pl-8 pr-3 rounded-lg bg-white border border-workspace-border text-xs text-workspace-ink placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-workspace-primary/25 focus:border-workspace-primary"
            />
          </div>

          {/* Filter chips */}
          <div className="flex items-center bg-slate-100 p-0.5 rounded-lg border border-workspace-border">
            {FILTER_OPTIONS.map((opt) => (
              <button
                key={opt.id}
                type="button"
                onClick={() => setFilter(opt.id)}
                className={`h-7 px-2.5 rounded-md text-xs font-medium transition-colors ${
                  filter === opt.id
                    ? "bg-white text-workspace-primary shadow-sm"
                    : "text-workspace-muted hover:text-workspace-ink"
                }`}
              >
                {opt.label}
              </button>
            ))}
          </div>

          <Button
            variant="ghost"
            size="sm"
            icon={
              <RefreshCw
                className={`w-3.5 h-3.5 ${isLoadingRecent ? "animate-spin" : ""}`}
              />
            }
            onClick={() => void refreshRecentFiles()}
            title="Kiểm tra lại trạng thái tệp"
            aria-label="Làm mới danh sách"
          />

          {recentFiles.length > 0 && (
            <Button
              variant="ghost"
              size="sm"
              icon={<Trash2 className="w-3.5 h-3.5" />}
              onClick={() => setConfirmClearOpen(true)}
              className="text-slate-500 hover:text-status-danger hover:bg-red-50"
            >
              Xóa lịch sử
            </Button>
          )}
        </div>
      </div>

      {filtered.length === 0 ? (
        <EmptyState
          icon={<FolderOpen className="w-6 h-6" />}
          title={
            recentFiles.length === 0
              ? "Chưa có tài liệu nào mở gần đây"
              : "Không tìm thấy tài liệu phù hợp"
          }
          description={
            recentFiles.length === 0
              ? "Mở tệp .docx, .xlsx hoặc .pdf từ máy tính để bắt đầu làm việc. Mọi lịch sử đều lưu nội bộ trên thiết bị."
              : "Thử thay đổi từ khóa tìm kiếm hoặc chuyển bộ lọc sang 'Tất cả'."
          }
          action={
            recentFiles.length === 0 ? (
              <Button
                variant="primary"
                size="sm"
                icon={<FolderOpen className="w-4 h-4" />}
                onClick={() => void openFromDisk()}
              >
                Mở tệp từ máy tính
              </Button>
            ) : undefined
          }
        />
      ) : (
        <div className="bg-white border border-workspace-border rounded-xl overflow-hidden shadow-card divide-y divide-slate-100">
          {filtered.map((file) => (
            <div
              key={file.path}
              onClick={() => handleOpen(file)}
              role="button"
              tabIndex={0}
              onKeyDown={(e) => {
                if (e.key === "Enter" || e.key === " ") {
                  e.preventDefault();
                  handleOpen(file);
                }
              }}
              className="group flex items-center gap-3.5 px-4 py-3 hover:bg-slate-50/90 transition-colors cursor-pointer"
            >
              <FileIcon fileType={file.fileType} exists={file.exists} />

              <div className="min-w-0 flex-1">
                <div className="flex items-center gap-2 min-w-0">
                  <span
                    className={`text-sm font-medium truncate ${
                      file.exists
                        ? "text-workspace-ink"
                        : "text-slate-500 line-through"
                    }`}
                  >
                    {file.name}
                  </span>
                  <ModuleBadge type={file.fileType} />
                  {file.pinned && (
                    <span className="inline-flex items-center gap-0.5 text-[10px] font-semibold text-workspace-primary bg-blue-50 px-1.5 py-0.5 rounded">
                      <Pin className="w-2.5 h-2.5" />
                      Đã ghim
                    </span>
                  )}
                  {!file.exists && (
                    <span className="inline-flex items-center gap-1 text-[11px] font-medium text-amber-700 bg-amber-50 border border-amber-200 px-1.5 py-0.5 rounded-md whitespace-nowrap">
                      <AlertTriangle className="w-3 h-3" />
                      Tệp không còn tồn tại
                    </span>
                  )}
                </div>
                <p
                  className="text-xs text-workspace-muted truncate mt-0.5"
                  title={file.path}
                >
                  {getDirectoryFromPath(file.path)}
                </p>
              </div>

              <div className="hidden sm:flex items-center gap-5 shrink-0 text-xs text-workspace-muted">
                <span className="w-16 text-right tabular-nums">
                  {formatFileSize(file.sizeBytes)}
                </span>
                <span className="w-24 text-right tabular-nums">
                  {formatRelativeTimeVi(file.lastOpenedAt)}
                </span>
              </div>

              <div
                className="flex items-center gap-1 shrink-0 opacity-70 group-hover:opacity-100 transition-opacity"
                onClick={(e) => e.stopPropagation()}
              >
                <button
                  type="button"
                  onClick={() => void togglePinRecentFile(file.path)}
                  title={file.pinned ? "Bỏ ghim" : "Ghim lên đầu"}
                  aria-label={file.pinned ? "Bỏ ghim tệp" : "Ghim tệp"}
                  className={`p-1.5 rounded-md transition-colors ${
                    file.pinned
                      ? "text-workspace-primary bg-blue-50 hover:bg-blue-100"
                      : "text-slate-400 hover:text-workspace-ink hover:bg-slate-200/70"
                  }`}
                >
                  <Pin className="w-3.5 h-3.5" />
                </button>
                <button
                  type="button"
                  onClick={() => void removeRecentFile(file.path)}
                  title="Xóa khỏi lịch sử"
                  aria-label="Xóa khỏi lịch sử"
                  className="p-1.5 rounded-md text-slate-400 hover:text-status-danger hover:bg-red-50 transition-colors"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>
          ))}
        </div>
      )}

      <Modal
        open={confirmClearOpen}
        title="Xóa toàn bộ lịch sử?"
        description="Thao tác này chỉ xóa danh sách tệp mở gần đây trong VN-Office, không xóa tệp gốc trên máy tính của bạn."
        onClose={() => setConfirmClearOpen(false)}
        footer={
          <>
            <Button
              variant="secondary"
              size="sm"
              onClick={() => setConfirmClearOpen(false)}
            >
              Hủy
            </Button>
            <Button
              variant="danger"
              size="sm"
              onClick={() => {
                setConfirmClearOpen(false);
                void clearRecentFiles();
              }}
            >
              Xóa lịch sử
            </Button>
          </>
        }
      />
    </section>
  );
}
