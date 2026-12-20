import { useEffect, useMemo, useState } from "react";
import { Loader2, Scissors } from "lucide-react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";
import { parsePageRanges, splitPdfBuffer } from "@/modules/pdf/pdfService";
import {
  buildErrorMessage,
  getFileNameFromPath,
  saveBytesToNewPath,
} from "@/services/fileService";
import { useAppStore } from "@/store/useAppStore";

interface PdfSplitModalProps {
  open: boolean;
  onClose: () => void;
  sourceName: string;
  sourceBytes: Uint8Array;
  totalPages: number;
  currentPage: number;
}

export function PdfSplitModal({
  open,
  onClose,
  sourceName,
  sourceBytes,
  totalPages,
  currentPage,
}: PdfSplitModalProps) {
  const settings = useAppStore((s) => s.settings);
  const openBufferAsPdfTab = useAppStore((s) => s.openBufferAsPdfTab);
  const addToast = useAppStore((s) => s.addToast);

  const [rangeText, setRangeText] = useState("1");
  const [isSplitting, setIsSplitting] = useState(false);
  const [submitError, setSubmitError] = useState<string | null>(null);

  useEffect(() => {
    if (open) {
      setRangeText(`${Math.max(1, Math.min(totalPages, currentPage))}`);
      setSubmitError(null);
    }
  }, [open, currentPage, totalPages]);

  const parsed = useMemo(
    () => parsePageRanges(rangeText, totalPages),
    [rangeText, totalPages]
  );

  const applyHalfPreset = (firstHalf: boolean) => {
    const mid = Math.max(1, Math.ceil(totalPages / 2));
    if (firstHalf) {
      setRangeText(mid === 1 ? "1" : `1-${mid}`);
    } else {
      const start = Math.min(totalPages, mid + 1);
      setRangeText(start === totalPages ? `${totalPages}` : `${start}-${totalPages}`);
    }
  };

  const handleSplit = async () => {
    if (parsed.error || parsed.pages.length === 0) return;
    setSubmitError(null);
    setIsSplitting(true);
    try {
      const splitBytes = await splitPdfBuffer(sourceBytes, parsed.pages);
      const baseName = sourceName.replace(/\.pdf$/i, "");
      const defaultName = `${baseName}-trang-${parsed.pages[0]}-${parsed.pages[parsed.pages.length - 1]}.pdf`;
      const result = await saveBytesToNewPath(
        defaultName,
        "pdf",
        splitBytes,
        settings
      );
      if (!result) {
        setIsSplitting(false);
        return;
      }

      const savedName = getFileNameFromPath(result.path);
      await openBufferAsPdfTab(splitBytes, result.path, savedName);
      addToast(
        "success",
        "Đã tách PDF thành công",
        `Đã tách ${parsed.pages.length} trang thành "${savedName}".`
      );
      onClose();
    } catch (error) {
      setSubmitError(buildErrorMessage(error, "Không thể tách tệp PDF."));
    } finally {
      setIsSplitting(false);
    }
  };

  return (
    <Modal
      open={open}
      title="Tách trang PDF"
      description={`Tài liệu hiện tại có ${totalPages} trang. Nhập các trang hoặc khoảng trang cần trích xuất thành tệp PDF mới.`}
      onClose={() => {
        if (!isSplitting) onClose();
      }}
      footer={
        <>
          <Button
            variant="secondary"
            size="sm"
            onClick={onClose}
            disabled={isSplitting}
          >
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            disabled={Boolean(parsed.error) || parsed.pages.length === 0 || isSplitting}
            icon={
              isSplitting ? (
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
              ) : (
                <Scissors className="w-3.5 h-3.5" />
              )
            }
            onClick={() => void handleSplit()}
          >
            {isSplitting ? "Đang tách..." : "Tách và lưu tệp mới..."}
          </Button>
        </>
      }
    >
      <div className="flex flex-col gap-3">
        <div className="flex flex-col gap-1.5">
          <label
            htmlFor="pdf-split-range"
            className="text-xs font-semibold text-workspace-ink"
          >
            Khoảng trang (ví dụ: 1-3, 5)
          </label>
          <input
            id="pdf-split-range"
            type="text"
            value={rangeText}
            onChange={(e) => setRangeText(e.target.value)}
            placeholder="Ví dụ: 1-3, 5"
            className="h-9 px-3 rounded-lg bg-white border border-workspace-border text-sm text-workspace-ink focus:outline-none focus:ring-2 focus:ring-workspace-primary/25 focus:border-workspace-primary"
          />
        </div>

        <div className="flex flex-wrap items-center gap-1.5">
          <button
            type="button"
            onClick={() => setRangeText(`${currentPage}`)}
            className="h-7 px-2.5 rounded-md text-xs font-medium bg-slate-100 hover:bg-slate-200 text-workspace-ink transition-colors"
          >
            Trang hiện tại ({currentPage})
          </button>
          {totalPages >= 2 && (
            <>
              <button
                type="button"
                onClick={() => applyHalfPreset(true)}
                className="h-7 px-2.5 rounded-md text-xs font-medium bg-slate-100 hover:bg-slate-200 text-workspace-ink transition-colors"
              >
                Nửa đầu
              </button>
              <button
                type="button"
                onClick={() => applyHalfPreset(false)}
                className="h-7 px-2.5 rounded-md text-xs font-medium bg-slate-100 hover:bg-slate-200 text-workspace-ink transition-colors"
              >
                Nửa sau
              </button>
            </>
          )}
        </div>

        {parsed.error ? (
          <p className="text-xs font-medium text-status-danger bg-red-50 border border-red-200 rounded-lg px-3 py-2">
            {parsed.error}
          </p>
        ) : (
          <p className="text-xs text-green-800 bg-green-50 border border-green-200 rounded-lg px-3 py-2">
            Sẽ tách <strong>{parsed.pages.length}</strong> trang:{" "}
            {parsed.pages.slice(0, 12).join(", ")}
            {parsed.pages.length > 12 ? ", ..." : ""}
          </p>
        )}

        {submitError && (
          <p className="text-xs font-medium text-status-danger bg-red-50 border border-red-200 rounded-lg px-3 py-2">
            {submitError}
          </p>
        )}
      </div>
    </Modal>
  );
}
