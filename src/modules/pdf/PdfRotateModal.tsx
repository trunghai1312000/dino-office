import { useEffect, useMemo, useState } from "react";
import { Loader2, RotateCcw, RotateCw } from "lucide-react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";
import { parsePageRanges, rotatePdfPages } from "@/modules/pdf/pdfService";
import { buildErrorMessage } from "@/services/fileService";

type RotateScope = "current" | "range" | "all";
type RotateAngle = 90 | 180 | 270;

interface PdfRotateModalProps {
  open: boolean;
  onClose: () => void;
  sourceBytes: Uint8Array;
  totalPages: number;
  currentPage: number;
  onRotated: (nextBytes: Uint8Array, summary: string) => void;
}

export function PdfRotateModal({
  open,
  onClose,
  sourceBytes,
  totalPages,
  currentPage,
  onRotated,
}: PdfRotateModalProps) {
  const [angle, setAngle] = useState<RotateAngle>(90);
  const [scope, setScope] = useState<RotateScope>("current");
  const [rangeText, setRangeText] = useState("1");
  const [isApplying, setIsApplying] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  useEffect(() => {
    if (open) {
      setRangeText(`${Math.max(1, Math.min(totalPages, currentPage))}`);
      setErrorMsg(null);
    }
  }, [open, currentPage, totalPages]);

  const parsedRange = useMemo(
    () => parsePageRanges(rangeText, totalPages),
    [rangeText, totalPages]
  );

  const canApply =
    scope !== "range" || (!parsedRange.error && parsedRange.pages.length > 0);

  const handleApply = async () => {
    if (!canApply) return;
    setErrorMsg(null);
    setIsApplying(true);
    try {
      const targetPages =
        scope === "current"
          ? [currentPage]
          : scope === "range"
            ? parsedRange.pages
            : undefined;

      const rotatedBytes = await rotatePdfPages(sourceBytes, angle, targetPages);
      const angleLabel =
        angle === 90
          ? "90° thuận chiều"
          : angle === 180
            ? "180°"
            : "90° ngược chiều";
      const scopeLabel =
        scope === "current"
          ? `trang ${currentPage}`
          : scope === "all"
            ? `toàn bộ ${totalPages} trang`
            : `${parsedRange.pages.length} trang`;

      onRotated(
        rotatedBytes,
        `Đã xoay ${angleLabel} cho ${scopeLabel}. Nhấn Ctrl+S để lưu tệp.`
      );
      onClose();
    } catch (error) {
      setErrorMsg(buildErrorMessage(error, "Không thể xoay trang PDF."));
    } finally {
      setIsApplying(false);
    }
  };

  return (
    <Modal
      open={open}
      title="Xoay trang PDF"
      description="Thay đổi được áp dụng trực tiếp trên bản xem hiện tại. Nhấn Lưu (Ctrl+S) để ghi xuống tệp."
      onClose={() => {
        if (!isApplying) onClose();
      }}
      footer={
        <>
          <Button
            variant="secondary"
            size="sm"
            onClick={onClose}
            disabled={isApplying}
          >
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            disabled={!canApply || isApplying}
            icon={
              isApplying ? (
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
              ) : (
                <RotateCw className="w-3.5 h-3.5" />
              )
            }
            onClick={() => void handleApply()}
          >
            {isApplying ? "Đang xoay..." : "Áp dụng xoay"}
          </Button>
        </>
      }
    >
      <div className="flex flex-col gap-4">
        {/* Angle selection */}
        <div className="flex flex-col gap-1.5">
          <span className="text-xs font-semibold text-workspace-ink">
            Góc xoay
          </span>
          <div className="grid grid-cols-3 gap-2">
            <button
              type="button"
              onClick={() => setAngle(90)}
              className={`h-10 rounded-lg border text-xs font-medium flex items-center justify-center gap-1.5 transition-colors ${
                angle === 90
                  ? "bg-blue-50 border-workspace-primary text-workspace-primary"
                  : "bg-white border-workspace-border text-workspace-muted hover:bg-slate-50"
              }`}
            >
              <RotateCw className="w-3.5 h-3.5" />
              90° phải
            </button>
            <button
              type="button"
              onClick={() => setAngle(180)}
              className={`h-10 rounded-lg border text-xs font-medium flex items-center justify-center gap-1.5 transition-colors ${
                angle === 180
                  ? "bg-blue-50 border-workspace-primary text-workspace-primary"
                  : "bg-white border-workspace-border text-workspace-muted hover:bg-slate-50"
              }`}
            >
              180°
            </button>
            <button
              type="button"
              onClick={() => setAngle(270)}
              className={`h-10 rounded-lg border text-xs font-medium flex items-center justify-center gap-1.5 transition-colors ${
                angle === 270
                  ? "bg-blue-50 border-workspace-primary text-workspace-primary"
                  : "bg-white border-workspace-border text-workspace-muted hover:bg-slate-50"
              }`}
            >
              <RotateCcw className="w-3.5 h-3.5" />
              90° trái
            </button>
          </div>
        </div>

        {/* Scope selection */}
        <div className="flex flex-col gap-2">
          <span className="text-xs font-semibold text-workspace-ink">
            Phạm vi áp dụng
          </span>
          <div className="flex flex-col gap-1.5 text-xs">
            <label className="flex items-center gap-2 cursor-pointer py-1">
              <input
                type="radio"
                name="rotate-scope"
                checked={scope === "current"}
                onChange={() => setScope("current")}
                className="accent-workspace-primary"
              />
              <span className="text-workspace-ink">
                Chỉ trang hiện tại (Trang {currentPage})
              </span>
            </label>
            <label className="flex items-center gap-2 cursor-pointer py-1">
              <input
                type="radio"
                name="rotate-scope"
                checked={scope === "all"}
                onChange={() => setScope("all")}
                className="accent-workspace-primary"
              />
              <span className="text-workspace-ink">
                Toàn bộ tài liệu ({totalPages} trang)
              </span>
            </label>
            <label className="flex items-center gap-2 cursor-pointer py-1">
              <input
                type="radio"
                name="rotate-scope"
                checked={scope === "range"}
                onChange={() => setScope("range")}
                className="accent-workspace-primary"
              />
              <span className="text-workspace-ink">Theo khoảng trang</span>
            </label>
          </div>

          {scope === "range" && (
            <div className="flex flex-col gap-1.5 pl-5">
              <input
                type="text"
                value={rangeText}
                onChange={(e) => setRangeText(e.target.value)}
                placeholder="Ví dụ: 1-3, 5"
                className="h-9 px-3 rounded-lg bg-white border border-workspace-border text-xs text-workspace-ink focus:outline-none focus:ring-2 focus:ring-workspace-primary/25 focus:border-workspace-primary"
              />
              {parsedRange.error && (
                <p className="text-[11px] font-medium text-status-danger">
                  {parsedRange.error}
                </p>
              )}
            </div>
          )}
        </div>

        {errorMsg && (
          <p className="text-xs font-medium text-status-danger bg-red-50 border border-red-200 rounded-lg px-3 py-2">
            {errorMsg}
          </p>
        )}
      </div>
    </Modal>
  );
}
