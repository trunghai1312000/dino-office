import { FileText, Maximize2, MessageSquareText, Minus, Plus } from "lucide-react";
import type { DocxDocumentConfig, DocxViewMode } from "@/modules/docx/types";

interface DocxStatusBarProps {
  currentPage: number;
  pageCount: number;
  words: number;
  chars: number;
  config: DocxDocumentConfig;
  viewMode: DocxViewMode;
  zoomPercent: number;
  lastAutosavedLabel: string | null;
  engineLabel?: string;
  commentsCount?: number;
  commentsOpen?: boolean;
  onToggleComments?: () => void;
  onChangeViewMode: (mode: DocxViewMode) => void;
  onChangeZoom: (zoom: number) => void;
  onOpenPageSetup: () => void;
}

export function DocxStatusBar({
  currentPage,
  pageCount,
  words,
  chars,
  config,
  viewMode,
  zoomPercent,
  lastAutosavedLabel,
  engineLabel,
  commentsCount = 0,
  commentsOpen = false,
  onToggleComments,
  onChangeViewMode,
  onChangeZoom,
  onOpenPageSetup,
}: DocxStatusBarProps) {
  const { margins } = config;
  const orientLabel = config.orientation === "landscape" ? "Ngang" : "Dọc";

  return (
    <div className="no-print shrink-0 h-8 bg-white border-t border-workspace-border px-3 flex items-center justify-between gap-3 text-[11px] text-workspace-muted select-none">
      {/* Left: Page X / Y | Words | Chars | Paper & Margins */}
      <div className="flex items-center gap-2.5 min-w-0 tabular-nums overflow-hidden">
        <span className="font-semibold text-workspace-ink whitespace-nowrap">
          Trang {currentPage} / {pageCount}
        </span>
        <span className="text-slate-300">|</span>
        <span className="whitespace-nowrap">
          <strong className="text-workspace-ink font-semibold">{words}</strong> từ
        </span>
        <span className="hidden sm:inline text-slate-300">|</span>
        <span className="hidden sm:inline whitespace-nowrap">
          <strong className="text-workspace-ink font-semibold">{chars}</strong> ký tự
        </span>
        <span className="hidden md:inline text-slate-300">|</span>
        <button
          type="button"
          onClick={onOpenPageSetup}
          title="Nhấn để mở Thiết lập trang"
          className="hidden md:inline truncate hover:text-workspace-primary transition-colors"
        >
          {config.paperSize} {orientLabel} · Lề {margins.top}/{margins.bottom}/{margins.left}/{margins.right} mm
        </button>
        {lastAutosavedLabel && (
          <>
            <span className="hidden lg:inline text-slate-300">|</span>
            <span className="hidden lg:inline text-green-700 font-medium whitespace-nowrap">
              Nháp {lastAutosavedLabel}
            </span>
          </>
        )}
        {engineLabel && (
          <>
            <span className="hidden xl:inline text-slate-300">|</span>
            <span
              title="Thông tin tài liệu"
              className="hidden xl:inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-blue-50 text-blue-700 border border-blue-200 text-[10px] font-medium whitespace-nowrap"
            >
              {engineLabel}
            </span>
          </>
        )}
      </div>

      {/* Right: Comments toggle + View mode toggle + Zoom slider */}
      <div className="flex items-center gap-2 shrink-0">
        {onToggleComments && (
          <button
            type="button"
            onClick={onToggleComments}
            title="Hiện/ẩn khung bình luận từ Word"
            className={`px-2 h-5 rounded flex items-center gap-1 text-[10px] font-medium border transition-colors whitespace-nowrap ${
              commentsOpen
                ? "bg-blue-50 text-blue-700 border-blue-200"
                : commentsCount > 0
                  ? "bg-amber-50 text-amber-800 border-amber-200 hover:bg-amber-100"
                  : "bg-slate-100 text-workspace-muted border-workspace-border hover:text-workspace-ink"
            }`}
          >
            <MessageSquareText className="w-3 h-3" />
            <span>Bình luận{commentsCount > 0 ? ` (${commentsCount})` : ""}</span>
          </button>
        )}
        <div className="hidden sm:flex items-center bg-slate-100 rounded-md p-0.5 border border-workspace-border">
          <button
            type="button"
            title="Bố trí in (Print Layout)"
            onClick={() => onChangeViewMode("print")}
            className={`px-1.5 h-5 rounded flex items-center gap-1 text-[10px] font-medium transition-colors ${
              viewMode === "print"
                ? "bg-white text-workspace-primary shadow-sm"
                : "text-workspace-muted hover:text-workspace-ink"
            }`}
          >
            <FileText className="w-3 h-3" />
            In
          </button>
          <button
            type="button"
            title="Rộng toàn màn hình"
            onClick={() => onChangeViewMode("wide")}
            className={`px-1.5 h-5 rounded flex items-center gap-1 text-[10px] font-medium transition-colors ${
              viewMode === "wide"
                ? "bg-white text-workspace-primary shadow-sm"
                : "text-workspace-muted hover:text-workspace-ink"
            }`}
          >
            <Maximize2 className="w-3 h-3" />
            Rộng
          </button>
        </div>

        <div className="flex items-center gap-1">
          <button
            type="button"
            onClick={() => onChangeZoom(Math.max(50, zoomPercent - 10))}
            aria-label="Thu nhỏ"
            className="w-5 h-5 rounded flex items-center justify-center hover:bg-slate-100 text-workspace-muted"
          >
            <Minus className="w-3 h-3" />
          </button>
          <input
            type="range"
            min={50}
            max={200}
            step={5}
            value={zoomPercent}
            onChange={(e) => onChangeZoom(Number(e.target.value))}
            aria-label="Thanh trượt thu phóng"
            className="w-20 sm:w-24 h-1 accent-workspace-primary cursor-pointer"
          />
          <button
            type="button"
            onClick={() => onChangeZoom(Math.min(200, zoomPercent + 10))}
            aria-label="Phóng to"
            className="w-5 h-5 rounded flex items-center justify-center hover:bg-slate-100 text-workspace-muted"
          >
            <Plus className="w-3 h-3" />
          </button>
          <button
            type="button"
            onClick={() => onChangeZoom(100)}
            title="Đặt lại 100%"
            className="w-9 text-right text-[11px] font-semibold text-workspace-ink tabular-nums hover:text-workspace-primary"
          >
            {zoomPercent}%
          </button>
        </div>
      </div>
    </div>
  );
}
