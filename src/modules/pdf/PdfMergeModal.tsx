import { useState } from "react";
import {
  ArrowDown,
  ArrowUp,
  FilePlus2,
  Loader2,
  Merge,
  Plus,
  Trash2,
} from "lucide-react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";
import { getPdfPageCount, mergePdfBuffers } from "@/modules/pdf/pdfService";
import {
  buildErrorMessage,
  formatFileSize,
  getFileNameFromPath,
  pickMultiplePdfs,
  readBytesFromDisk,
  saveBytesToNewPath,
} from "@/services/fileService";
import { useAppStore } from "@/store/useAppStore";

interface MergeQueueItem {
  id: string;
  name: string;
  path: string;
  bytes: Uint8Array;
  pageCount: number;
}

interface PdfMergeModalProps {
  open: boolean;
  onClose: () => void;
  currentPdf?: {
    name: string;
    path: string | null;
    bytes: Uint8Array | null;
  };
}

export function PdfMergeModal({
  open,
  onClose,
  currentPdf,
}: PdfMergeModalProps) {
  const settings = useAppStore((s) => s.settings);
  const openBufferAsPdfTab = useAppStore((s) => s.openBufferAsPdfTab);
  const addToast = useAppStore((s) => s.addToast);

  const [items, setItems] = useState<MergeQueueItem[]>([]);
  const [isLoadingFiles, setIsLoadingFiles] = useState(false);
  const [isMerging, setIsMerging] = useState(false);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);

  const totalPages = items.reduce((acc, item) => acc + item.pageCount, 0);

  const handleClose = () => {
    if (isMerging) return;
    setErrorMsg(null);
    onClose();
  };

  const handleAddFiles = async () => {
    setErrorMsg(null);
    setIsLoadingFiles(true);
    try {
      const selected = await pickMultiplePdfs();
      if (selected.length === 0) {
        setIsLoadingFiles(false);
        return;
      }

      const added: MergeQueueItem[] = [];
      for (const file of selected) {
        const bytes = await readBytesFromDisk(file.path);
        const pageCount = await getPdfPageCount(bytes);
        added.push({
          id: `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
          name: file.name,
          path: file.path,
          bytes,
          pageCount,
        });
      }
      setItems((prev) => [...prev, ...added]);
    } catch (error) {
      setErrorMsg(
        buildErrorMessage(error, "Không thể đọc một hoặc nhiều tệp PDF đã chọn.")
      );
    } finally {
      setIsLoadingFiles(false);
    }
  };

  const handleAddCurrent = async () => {
    if (!currentPdf?.bytes) return;
    setErrorMsg(null);
    setIsLoadingFiles(true);
    try {
      const pageCount = await getPdfPageCount(currentPdf.bytes);
      setItems((prev) => [
        ...prev,
        {
          id: `${Date.now()}-${Math.random().toString(36).slice(2, 7)}`,
          name: currentPdf.name,
          path: currentPdf.path ?? currentPdf.name,
          bytes: currentPdf.bytes!.slice(),
          pageCount,
        },
      ]);
    } catch (error) {
      setErrorMsg(
        buildErrorMessage(error, "Không thể thêm tệp PDF đang mở.")
      );
    } finally {
      setIsLoadingFiles(false);
    }
  };

  const moveItem = (index: number, delta: -1 | 1) => {
    setItems((prev) => {
      const target = index + delta;
      if (target < 0 || target >= prev.length) return prev;
      const next = [...prev];
      const [moved] = next.splice(index, 1);
      next.splice(target, 0, moved);
      return next;
    });
  };

  const removeItem = (id: string) => {
    setItems((prev) => prev.filter((item) => item.id !== id));
  };

  const handleMergeAndSave = async () => {
    if (items.length < 2) {
      setErrorMsg("Vui lòng chọn ít nhất 2 tệp PDF để gộp.");
      return;
    }

    setErrorMsg(null);
    setIsMerging(true);
    try {
      const mergedBytes = await mergePdfBuffers(items.map((i) => i.bytes));
      const defaultName = `Tai-lieu-da-gop-${items.length}-file.pdf`;
      const result = await saveBytesToNewPath(
        defaultName,
        "pdf",
        mergedBytes,
        settings
      );
      if (!result) {
        setIsMerging(false);
        return;
      }

      const savedName = getFileNameFromPath(result.path);
      await openBufferAsPdfTab(mergedBytes, result.path, savedName);
      addToast(
        "success",
        "Đã gộp PDF thành công",
        `Đã gộp ${items.length} tệp (${totalPages} trang) thành "${savedName}".`
      );
      setItems([]);
      onClose();
    } catch (error) {
      setErrorMsg(buildErrorMessage(error, "Không thể gộp các tệp PDF đã chọn."));
    } finally {
      setIsMerging(false);
    }
  };

  return (
    <Modal
      open={open}
      title="Gộp nhiều tệp PDF"
      description="Chọn từ 2 tệp PDF trở lên và sắp xếp thứ tự ghép thành một tệp mới hoàn toàn offline."
      onClose={handleClose}
      footer={
        <>
          <Button
            variant="secondary"
            size="sm"
            onClick={handleClose}
            disabled={isMerging}
          >
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            disabled={items.length < 2 || isMerging}
            icon={
              isMerging ? (
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
              ) : (
                <Merge className="w-3.5 h-3.5" />
              )
            }
            onClick={() => void handleMergeAndSave()}
          >
            {isMerging ? "Đang gộp..." : "Gộp và lưu tệp mới..."}
          </Button>
        </>
      }
    >
      <div className="flex flex-col gap-3">
        <div className="flex flex-wrap items-center gap-2">
          <Button
            variant="secondary"
            size="sm"
            disabled={isLoadingFiles || isMerging}
            icon={
              isLoadingFiles ? (
                <Loader2 className="w-3.5 h-3.5 animate-spin" />
              ) : (
                <Plus className="w-3.5 h-3.5" />
              )
            }
            onClick={() => void handleAddFiles()}
          >
            Thêm tệp PDF...
          </Button>

          {currentPdf?.bytes && (
            <Button
              variant="ghost"
              size="sm"
              disabled={isLoadingFiles || isMerging}
              icon={<FilePlus2 className="w-3.5 h-3.5" />}
              onClick={() => void handleAddCurrent()}
            >
              Thêm tệp đang mở
            </Button>
          )}
        </div>

        {items.length === 0 ? (
          <div className="rounded-lg border border-dashed border-slate-300 bg-slate-50 py-6 px-4 text-center text-xs text-workspace-muted">
            Chưa có tệp nào trong danh sách gộp. Nhấn &ldquo;Thêm tệp PDF...&rdquo; để bắt đầu.
          </div>
        ) : (
          <div className="max-h-60 overflow-y-auto rounded-lg border border-workspace-border divide-y divide-slate-100">
            {items.map((item, idx) => (
              <div
                key={item.id}
                className="flex items-center gap-2 px-3 py-2 bg-white text-xs"
              >
                <span className="w-5 text-center font-semibold text-slate-400 tabular-nums shrink-0">
                  {idx + 1}
                </span>
                <div className="min-w-0 flex-1">
                  <p className="font-medium text-workspace-ink truncate">
                    {item.name}
                  </p>
                  <p className="text-[11px] text-workspace-muted tabular-nums">
                    {item.pageCount} trang · {formatFileSize(item.bytes.byteLength)}
                  </p>
                </div>
                <div className="flex items-center gap-0.5 shrink-0">
                  <button
                    type="button"
                    disabled={idx === 0 || isMerging}
                    onClick={() => moveItem(idx, -1)}
                    aria-label="Chuyển lên"
                    className="p-1 rounded text-slate-400 hover:text-workspace-ink hover:bg-slate-100 disabled:opacity-30"
                  >
                    <ArrowUp className="w-3.5 h-3.5" />
                  </button>
                  <button
                    type="button"
                    disabled={idx === items.length - 1 || isMerging}
                    onClick={() => moveItem(idx, 1)}
                    aria-label="Chuyển xuống"
                    className="p-1 rounded text-slate-400 hover:text-workspace-ink hover:bg-slate-100 disabled:opacity-30"
                  >
                    <ArrowDown className="w-3.5 h-3.5" />
                  </button>
                  <button
                    type="button"
                    disabled={isMerging}
                    onClick={() => removeItem(item.id)}
                    aria-label="Xóa khỏi danh sách"
                    className="p-1 rounded text-slate-400 hover:text-status-danger hover:bg-red-50 disabled:opacity-30"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </button>
                </div>
              </div>
            ))}
          </div>
        )}

        {items.length > 0 && (
          <p className="text-[11px] text-workspace-muted tabular-nums">
            Tổng cộng: <strong>{items.length}</strong> tệp ·{" "}
            <strong>{totalPages}</strong> trang sau khi gộp.
          </p>
        )}

        {errorMsg && (
          <p className="text-xs font-medium text-status-danger bg-red-50 border border-red-200 rounded-lg px-3 py-2">
            {errorMsg}
          </p>
        )}
      </div>
    </Modal>
  );
}
