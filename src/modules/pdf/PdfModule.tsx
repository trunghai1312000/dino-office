import { useCallback, useEffect, useRef, useState } from "react";
import * as pdfjsLib from "pdfjs-dist";
import pdfWorkerUrl from "pdfjs-dist/build/pdf.worker.min.mjs?url";
import {
  AlertTriangle,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  ChevronUp,
  FileSearch,
  FolderOpen,
  Loader2,
  Maximize2,
  Merge,
  Minus,
  PenTool,
  Plus,
  RotateCw,
  Scissors,
  Search,
  X,
} from "lucide-react";
import { Button } from "@/components/ui/Button";
import { EmptyState } from "@/components/ui/EmptyState";
import { PdfMergeModal } from "@/modules/pdf/PdfMergeModal";
import { PdfRotateModal } from "@/modules/pdf/PdfRotateModal";
import {
  type SignatureDraft,
  type SignaturePlacement,
} from "@/modules/pdf/PdfSignatureOverlay";
import { PdfSplitModal } from "@/modules/pdf/PdfSplitModal";
import { PdfViewer } from "@/modules/pdf/PdfViewer";
import { embedSignatureImage } from "@/modules/pdf/pdfService";
import { getTabBuffer, setTabBuffer } from "@/services/documentBufferStore";
import {
  buildErrorMessage,
  pickSignatureImage,
  readBytesFromDisk,
} from "@/services/fileService";
import { useAppStore } from "@/store/useAppStore";

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

interface SearchMatch {
  pageNumber: number;
  indexOnPage: number;
}

const ZOOM_PRESETS = [50, 75, 100, 125, 150, 200];

function loadImageDimensions(
  objectUrl: string
): Promise<{ width: number; height: number }> {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () =>
      resolve({ width: img.naturalWidth, height: img.naturalHeight });
    img.onerror = () => reject(new Error("Không thể đọc kích thước ảnh chữ ký."));
    img.src = objectUrl;
  });
}

export default function PdfModule() {
  const openTabs = useAppStore((s) => s.openTabs);
  const activeTabId = useAppStore((s) => s.activeTabId);
  const tabBufferVersions = useAppStore((s) => s.tabBufferVersions);
  const openFromDisk = useAppStore((s) => s.openFromDisk);
  const updateTabBinaryBuffer = useAppStore((s) => s.updateTabBinaryBuffer);
  const addToast = useAppStore((s) => s.addToast);

  const activeTab =
    openTabs.find((t) => t.id === activeTabId && t.moduleType === "pdf") ??
    openTabs.find((t) => t.moduleType === "pdf") ??
    null;

  const bufferVersion = activeTab ? tabBufferVersions[activeTab.id] ?? 0 : 0;

  const [pdfDoc, setPdfDoc] = useState<pdfjsLib.PDFDocumentProxy | null>(null);
  const [pdfBytes, setPdfBytes] = useState<Uint8Array | null>(null);
  const [isLoading, setIsLoading] = useState(false);
  const [loadError, setLoadError] = useState<string | null>(null);

  const [currentPage, setCurrentPage] = useState(1);
  const [pageInput, setPageInput] = useState("1");
  const [zoomPercent, setZoomPercent] = useState(100);
  const [viewRotation, setViewRotation] = useState(0);

  // Search state
  const [searchOpen, setSearchOpen] = useState(false);
  const [searchQuery, setSearchQuery] = useState("");
  const [searchMatches, setSearchMatches] = useState<SearchMatch[]>([]);
  const [activeMatchIdx, setActiveMatchIdx] = useState(-1);
  const [isSearching, setIsSearching] = useState(false);
  const [hasNoTextLayer, setHasNoTextLayer] = useState(false);
  const searchInputRef = useRef<HTMLInputElement | null>(null);

  // Modals & signature state
  const [mergeModalOpen, setMergeModalOpen] = useState(false);
  const [splitModalOpen, setSplitModalOpen] = useState(false);
  const [rotateModalOpen, setRotateModalOpen] = useState(false);
  const [signatureDraft, setSignatureDraft] = useState<SignatureDraft | null>(
    null
  );
  const [isApplyingSignature, setIsApplyingSignature] = useState(false);

  const totalPages = pdfDoc?.numPages ?? 0;

  // Cleanup object URL on signature change/unmount
  useEffect(() => {
    return () => {
      if (signatureDraft?.objectUrl) {
        URL.revokeObjectURL(signatureDraft.objectUrl);
      }
    };
  }, [signatureDraft]);

  // Load PDF bytes and create PDFDocumentProxy whenever active tab or its buffer version changes
  useEffect(() => {
    let cancelled = false;
    let loadedDoc: pdfjsLib.PDFDocumentProxy | null = null;

    const loadActivePdf = async () => {
      if (!activeTab) {
        setPdfDoc((prev) => {
          if (prev) void prev.destroy();
          return null;
        });
        setPdfBytes(null);
        setLoadError(null);
        return;
      }

      let bytes = getTabBuffer(activeTab.id) ?? null;

      if (!bytes && !activeTab.filePath) {
        setPdfDoc((prev) => {
          if (prev) void prev.destroy();
          return null;
        });
        setPdfBytes(null);
        setLoadError(null);
        return;
      }

      setIsLoading(true);
      setLoadError(null);

      try {
        if (!bytes && activeTab.filePath) {
          bytes = await readBytesFromDisk(activeTab.filePath);
          if (cancelled) return;
          setTabBuffer(activeTab.id, bytes);
        }

        if (!bytes) {
          throw new Error("Không tìm thấy dữ liệu PDF.");
        }

        // CRITICAL: pass bytes.slice() so PDF.js worker transfer never detaches our cached buffer
        const loadingTask = pdfjsLib.getDocument({
          data: bytes.slice(),
          isEvalSupported: false,
          useSystemFonts: true,
        });
        loadedDoc = await loadingTask.promise;

        if (cancelled) {
          await loadedDoc.destroy();
          return;
        }

        setPdfBytes(bytes);
        setPdfDoc((prev) => {
          if (prev && prev !== loadedDoc) void prev.destroy();
          return loadedDoc;
        });
        setCurrentPage((prev) =>
          Math.max(1, Math.min(loadedDoc!.numPages, prev))
        );
      } catch (error) {
        if (cancelled) return;
        setPdfDoc((prev) => {
          if (prev) void prev.destroy();
          return null;
        });
        setPdfBytes(null);
        setLoadError(
          buildErrorMessage(
            error,
            "Không thể mở tệp PDF. Tệp có thể bị hỏng hoặc được bảo vệ bằng mật khẩu."
          )
        );
      } finally {
        if (!cancelled) {
          setIsLoading(false);
        }
      }
    };

    void loadActivePdf();

    return () => {
      cancelled = true;
    };
  }, [activeTab?.id, activeTab?.filePath, bufferVersion]);

  // Reset page & search when switching between different tabs
  useEffect(() => {
    setCurrentPage(1);
    setPageInput("1");
    setViewRotation(0);
    setSearchQuery("");
    setSearchMatches([]);
    setActiveMatchIdx(-1);
    setHasNoTextLayer(false);
    setSignatureDraft(null);
  }, [activeTab?.id]);

  // Keep page input synchronized
  useEffect(() => {
    setPageInput(String(currentPage));
  }, [currentPage]);

  // Cleanup PDFDocumentProxy on unmount
  useEffect(() => {
    return () => {
      if (pdfDoc) {
        void pdfDoc.destroy();
      }
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // Perform offline text search across all pages
  useEffect(() => {
    let cancelled = false;
    const trimmed = searchQuery.trim().toLowerCase();

    if (!pdfDoc || !trimmed) {
      setSearchMatches([]);
      setActiveMatchIdx(-1);
      setHasNoTextLayer(false);
      setIsSearching(false);
      return;
    }

    const timer = window.setTimeout(async () => {
      setIsSearching(true);
      try {
        const matches: SearchMatch[] = [];
        let totalTextChars = 0;

        for (let p = 1; p <= pdfDoc.numPages; p++) {
          if (cancelled) return;
          const page = await pdfDoc.getPage(p);
          const content = await page.getTextContent();
          let pageMatchIdx = 0;

          for (const item of content.items) {
            if (!("str" in item) || !item.str) continue;
            totalTextChars += item.str.trim().length;
            const lower = item.str.toLowerCase();
            let pos = 0;
            while (pos < lower.length) {
              const found = lower.indexOf(trimmed, pos);
              if (found === -1) break;
              matches.push({ pageNumber: p, indexOnPage: pageMatchIdx });
              pageMatchIdx += 1;
              pos = found + trimmed.length;
            }
          }
        }

        if (cancelled) return;
        setSearchMatches(matches);
        setHasNoTextLayer(totalTextChars === 0);
        if (matches.length > 0) {
          setActiveMatchIdx(0);
          setCurrentPage(matches[0].pageNumber);
        } else {
          setActiveMatchIdx(-1);
        }
      } catch {
        if (!cancelled) {
          setSearchMatches([]);
          setActiveMatchIdx(-1);
        }
      } finally {
        if (!cancelled) setIsSearching(false);
      }
    }, 250);

    return () => {
      cancelled = true;
      window.clearTimeout(timer);
    };
  }, [pdfDoc, searchQuery]);

  // Keyboard navigation (ArrowLeft/Right, PageUp/Down, Ctrl+F)
  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "f" && pdfDoc) {
        e.preventDefault();
        setSearchOpen(true);
        window.setTimeout(() => searchInputRef.current?.focus(), 0);
        return;
      }

      const target = e.target as HTMLElement | null;
      const isTyping =
        target &&
        (target.tagName === "INPUT" ||
          target.tagName === "TEXTAREA" ||
          target.tagName === "SELECT" ||
          target.isContentEditable);
      if (isTyping || !pdfDoc || mergeModalOpen || splitModalOpen || rotateModalOpen) {
        return;
      }

      if (e.key === "ArrowLeft" || e.key === "PageUp") {
        e.preventDefault();
        setCurrentPage((p) => Math.max(1, p - 1));
      } else if (e.key === "ArrowRight" || e.key === "PageDown") {
        e.preventDefault();
        setCurrentPage((p) => Math.min(pdfDoc.numPages, p + 1));
      }
    };

    window.addEventListener("keydown", handleKeyDown);
    return () => window.removeEventListener("keydown", handleKeyDown);
  }, [pdfDoc, mergeModalOpen, splitModalOpen, rotateModalOpen]);

  const handlePageJumpSubmit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!pdfDoc) return;
    const parsed = Number(pageInput.trim());
    if (Number.isInteger(parsed) && parsed >= 1 && parsed <= pdfDoc.numPages) {
      setCurrentPage(parsed);
    } else {
      setPageInput(String(currentPage));
    }
  };

  const handleStepMatch = (delta: -1 | 1) => {
    if (searchMatches.length === 0) return;
    const next =
      (activeMatchIdx + delta + searchMatches.length) % searchMatches.length;
    setActiveMatchIdx(next);
    setCurrentPage(searchMatches[next].pageNumber);
  };

  const handleFitWidth = useCallback(async () => {
    if (!pdfDoc) return;
    try {
      const page = await pdfDoc.getPage(currentPage);
      const totalRot = ((page.rotate || 0) + viewRotation) % 360;
      const vp = page.getViewport({ scale: 1, rotation: totalRot });
      const available = Math.max(360, window.innerWidth - 460);
      const fit = Math.round((available / vp.width) * 100);
      setZoomPercent(Math.max(50, Math.min(200, fit)));
    } catch {
      setZoomPercent(100);
    }
  }, [pdfDoc, currentPage, viewRotation]);

  const handlePickSignature = async () => {
    try {
      const selected = await pickSignatureImage();
      if (!selected) return;

      const blob = new Blob([new Uint8Array(selected.bytes)], {
        type: selected.mimeType,
      });
      const objectUrl = URL.createObjectURL(blob);
      const dims = await loadImageDimensions(objectUrl);

      setSignatureDraft({
        name: selected.name,
        bytes: selected.bytes,
        mimeType: selected.mimeType,
        objectUrl,
        naturalWidth: dims.width,
        naturalHeight: dims.height,
      });
    } catch (error) {
      addToast(
        "danger",
        "Không thể tải ảnh chữ ký",
        buildErrorMessage(error, "Vui lòng chọn tệp PNG hoặc JPG hợp lệ.")
      );
    }
  };

  const handleApplySignature = async (placement: SignaturePlacement) => {
    if (!activeTab || !pdfBytes || !signatureDraft) return;
    setIsApplyingSignature(true);
    try {
      const updated = await embedSignatureImage(pdfBytes, {
        pageNumberOneBased: currentPage,
        imageBytes: signatureDraft.bytes,
        mimeType: signatureDraft.mimeType,
        xPct: placement.xPct,
        yPct: placement.yPct,
        widthPct: placement.widthPct,
        heightPct: placement.heightPct,
      });

      updateTabBinaryBuffer(activeTab.id, updated, true);
      setSignatureDraft(null);
      addToast(
        "success",
        "Đã chèn ảnh chữ ký",
        `Đã đặt chữ ký lên trang ${currentPage}. Nhấn Lưu (Ctrl+S) để ghi tệp.`
      );
    } catch (error) {
      addToast(
        "danger",
        "Chèn chữ ký thất bại",
        buildErrorMessage(error, "Đã xảy ra lỗi khi nhúng ảnh vào PDF.")
      );
    } finally {
      setIsApplyingSignature(false);
    }
  };

  const activeMatch =
    activeMatchIdx >= 0 && activeMatchIdx < searchMatches.length
      ? searchMatches[activeMatchIdx]
      : null;
  const activeMatchIndexOnPage =
    activeMatch && activeMatch.pageNumber === currentPage
      ? activeMatch.indexOnPage
      : null;

  const hasLoadedPdf = Boolean(activeTab && pdfDoc && pdfBytes);

  return (
    <div className="flex-1 flex flex-col min-h-0">
      {/* Empty state when no PDF file is loaded */}
      {!hasLoadedPdf && !isLoading && (
        <div className="flex-1 flex items-center justify-center p-8">
          <EmptyState
            className="max-w-lg w-full"
            icon={
              loadError ? (
                <AlertTriangle className="w-6 h-6 text-status-danger" />
              ) : (
                <FileSearch className="w-6 h-6" />
              )
            }
            title={
              loadError
                ? "Không thể mở tài liệu PDF"
                : "Chưa có tài liệu PDF nào đang mở"
            }
            description={
              loadError
                ? loadError
                : "Mở tệp .pdf từ máy tính để xem mượt, tìm kiếm văn bản, tách, xoay trang, chèn chữ ký — hoặc gộp nhiều tệp PDF offline ngay tại đây."
            }
            action={
              <>
                <Button
                  variant="primary"
                  size="sm"
                  icon={<FolderOpen className="w-4 h-4" />}
                  onClick={() => void openFromDisk()}
                >
                  Mở tệp .pdf
                </Button>
                <Button
                  variant="secondary"
                  size="sm"
                  icon={<Merge className="w-4 h-4" />}
                  onClick={() => setMergeModalOpen(true)}
                >
                  Gộp nhiều PDF
                </Button>
              </>
            }
          />
        </div>
      )}

      {/* Loading state */}
      {isLoading && (
        <div className="flex-1 flex flex-col items-center justify-center gap-3 text-workspace-muted">
          <Loader2 className="w-6 h-6 animate-spin text-workspace-primary" />
          <p className="text-xs font-medium">Đang tải tài liệu PDF offline...</p>
        </div>
      )}

      {/* Active PDF Toolbar + Viewer */}
      {hasLoadedPdf && pdfDoc && pdfBytes && activeTab && !isLoading && (
        <>
          <div className="no-print shrink-0 h-11 bg-white border-b border-workspace-border px-3 flex items-center justify-between gap-2 overflow-x-auto">
            {/* Left: Offline PDF Tools */}
            <div className="flex items-center gap-1 shrink-0">
              <Button
                variant="ghost"
                size="sm"
                icon={<Merge className="w-3.5 h-3.5" />}
                onClick={() => setMergeModalOpen(true)}
              >
                Gộp PDF
              </Button>
              <Button
                variant="ghost"
                size="sm"
                icon={<Scissors className="w-3.5 h-3.5" />}
                onClick={() => setSplitModalOpen(true)}
              >
                Tách trang
              </Button>
              <Button
                variant="ghost"
                size="sm"
                icon={<RotateCw className="w-3.5 h-3.5" />}
                onClick={() => setRotateModalOpen(true)}
              >
                Xoay trang
              </Button>
              <Button
                variant={signatureDraft ? "secondary" : "ghost"}
                size="sm"
                icon={<PenTool className="w-3.5 h-3.5" />}
                onClick={() => void handlePickSignature()}
              >
                Chèn chữ ký
              </Button>
            </div>

            {/* Center: Page Jump + Search */}
            <div className="flex items-center gap-2 shrink-0">
              <div className="flex items-center gap-1">
                <button
                  type="button"
                  disabled={currentPage <= 1}
                  onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
                  aria-label="Trang trước"
                  className="w-7 h-7 rounded-md flex items-center justify-center text-workspace-muted hover:bg-slate-100 disabled:opacity-30"
                >
                  <ChevronLeft className="w-4 h-4" />
                </button>
                <form onSubmit={handlePageJumpSubmit} className="flex items-center gap-1">
                  <input
                    type="text"
                    inputMode="numeric"
                    value={pageInput}
                    onChange={(e) => setPageInput(e.target.value)}
                    onBlur={handlePageJumpSubmit}
                    aria-label="Số trang hiện tại"
                    className="w-10 h-6 text-center text-xs font-semibold tabular-nums rounded border border-workspace-border bg-white text-workspace-ink focus:outline-none focus:ring-2 focus:ring-workspace-primary/25"
                  />
                  <span className="text-xs text-workspace-muted tabular-nums">
                    / {totalPages}
                  </span>
                </form>
                <button
                  type="button"
                  disabled={currentPage >= totalPages}
                  onClick={() =>
                    setCurrentPage((p) => Math.min(totalPages, p + 1))
                  }
                  aria-label="Trang tiếp"
                  className="w-7 h-7 rounded-md flex items-center justify-center text-workspace-muted hover:bg-slate-100 disabled:opacity-30"
                >
                  <ChevronRight className="w-4 h-4" />
                </button>
              </div>

              <span className="h-4 w-px bg-slate-200" />

              {!searchOpen ? (
                <button
                  type="button"
                  onClick={() => {
                    setSearchOpen(true);
                    window.setTimeout(() => searchInputRef.current?.focus(), 0);
                  }}
                  title="Tìm trong PDF (Ctrl+F)"
                  aria-label="Tìm kiếm trong PDF"
                  className="h-7 px-2 rounded-md flex items-center gap-1 text-xs font-medium text-workspace-muted hover:text-workspace-ink hover:bg-slate-100"
                >
                  <Search className="w-3.5 h-3.5" />
                  <span className="hidden xl:inline">Tìm</span>
                </button>
              ) : (
                <div className="flex items-center gap-1 bg-slate-50 border border-workspace-border rounded-lg px-2 h-7">
                  <Search className="w-3 h-3 text-slate-400 shrink-0" />
                  <input
                    ref={searchInputRef}
                    type="text"
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === "Enter") {
                        e.preventDefault();
                        handleStepMatch(e.shiftKey ? -1 : 1);
                      } else if (e.key === "Escape") {
                        setSearchOpen(false);
                        setSearchQuery("");
                      }
                    }}
                    placeholder="Tìm văn bản..."
                    className="w-28 bg-transparent text-xs text-workspace-ink placeholder:text-slate-400 focus:outline-none"
                  />
                  {isSearching ? (
                    <Loader2 className="w-3 h-3 animate-spin text-slate-400" />
                  ) : searchQuery.trim() ? (
                    <span className="text-[10px] font-medium text-workspace-muted tabular-nums whitespace-nowrap">
                      {hasNoTextLayer
                        ? "PDF ảnh"
                        : searchMatches.length > 0
                          ? `${activeMatchIdx + 1}/${searchMatches.length}`
                          : "0 kết quả"}
                    </span>
                  ) : null}
                  <button
                    type="button"
                    disabled={searchMatches.length === 0}
                    onClick={() => handleStepMatch(-1)}
                    aria-label="Kết quả trước"
                    className="p-0.5 rounded text-slate-400 hover:text-workspace-ink disabled:opacity-30"
                  >
                    <ChevronUp className="w-3.5 h-3.5" />
                  </button>
                  <button
                    type="button"
                    disabled={searchMatches.length === 0}
                    onClick={() => handleStepMatch(1)}
                    aria-label="Kết quả tiếp"
                    className="p-0.5 rounded text-slate-400 hover:text-workspace-ink disabled:opacity-30"
                  >
                    <ChevronDown className="w-3.5 h-3.5" />
                  </button>
                  <button
                    type="button"
                    onClick={() => {
                      setSearchOpen(false);
                      setSearchQuery("");
                    }}
                    aria-label="Đóng tìm kiếm"
                    className="p-0.5 rounded text-slate-400 hover:text-workspace-ink"
                  >
                    <X className="w-3.5 h-3.5" />
                  </button>
                </div>
              )}
            </div>

            {/* Right: View Rotation + Zoom */}
            <div className="flex items-center gap-1 shrink-0">
              <button
                type="button"
                onClick={() => setViewRotation((r) => (r + 90) % 360)}
                title="Xoay chế độ xem 90° (không sửa tệp)"
                aria-label="Xoay chế độ xem"
                className="w-7 h-7 rounded-md flex items-center justify-center text-workspace-muted hover:bg-slate-100"
              >
                <RotateCw className="w-3.5 h-3.5" />
              </button>

              <span className="h-4 w-px bg-slate-200 mx-0.5" />

              <button
                type="button"
                onClick={() => setZoomPercent((z) => Math.max(50, z - 25))}
                aria-label="Thu nhỏ"
                className="w-7 h-7 rounded-md flex items-center justify-center text-workspace-muted hover:bg-slate-100"
              >
                <Minus className="w-3.5 h-3.5" />
              </button>

              <select
                value={ZOOM_PRESETS.includes(zoomPercent) ? zoomPercent : ""}
                onChange={(e) => {
                  const val = Number(e.target.value);
                  if (val) setZoomPercent(val);
                }}
                aria-label="Mức thu phóng"
                className="h-6 px-1.5 rounded border border-workspace-border bg-white text-xs font-semibold tabular-nums text-workspace-ink focus:outline-none"
              >
                {!ZOOM_PRESETS.includes(zoomPercent) && (
                  <option value="">{zoomPercent}%</option>
                )}
                {ZOOM_PRESETS.map((z) => (
                  <option key={z} value={z}>
                    {z}%
                  </option>
                ))}
              </select>

              <button
                type="button"
                onClick={() => setZoomPercent((z) => Math.min(200, z + 25))}
                aria-label="Phóng to"
                className="w-7 h-7 rounded-md flex items-center justify-center text-workspace-muted hover:bg-slate-100"
              >
                <Plus className="w-3.5 h-3.5" />
              </button>

              <button
                type="button"
                onClick={() => void handleFitWidth()}
                title="Vừa chiều ngang khung"
                aria-label="Vừa khung"
                className="w-7 h-7 rounded-md flex items-center justify-center text-workspace-muted hover:bg-slate-100"
              >
                <Maximize2 className="w-3.5 h-3.5" />
              </button>
            </div>
          </div>

          {hasNoTextLayer && searchQuery.trim() && (
            <div className="no-print shrink-0 bg-amber-50 border-b border-amber-200 px-4 py-1.5 text-[11px] text-amber-800">
              Tệp PDF này không chứa lớp văn bản (có thể là bản quét/ảnh), nên không thể tìm kiếm chữ.
            </div>
          )}

          <PdfViewer
            pdfDoc={pdfDoc}
            currentPage={currentPage}
            zoomPercent={zoomPercent}
            viewRotation={viewRotation}
            searchQuery={searchQuery}
            activeMatchIndexOnPage={activeMatchIndexOnPage}
            signatureDraft={signatureDraft}
            isApplyingSignature={isApplyingSignature}
            onSelectPage={setCurrentPage}
            onApplySignature={(placement) => void handleApplySignature(placement)}
            onChangeSignatureImage={() => void handlePickSignature()}
            onCancelSignature={() => setSignatureDraft(null)}
          />
        </>
      )}

      {/* Modals */}
      <PdfMergeModal
        open={mergeModalOpen}
        onClose={() => setMergeModalOpen(false)}
        currentPdf={
          activeTab && pdfBytes
            ? {
                name: activeTab.title,
                path: activeTab.filePath,
                bytes: pdfBytes,
              }
            : undefined
        }
      />

      {activeTab && pdfBytes && totalPages > 0 && (
        <>
          <PdfSplitModal
            open={splitModalOpen}
            onClose={() => setSplitModalOpen(false)}
            sourceName={activeTab.title}
            sourceBytes={pdfBytes}
            totalPages={totalPages}
            currentPage={currentPage}
          />
          <PdfRotateModal
            open={rotateModalOpen}
            onClose={() => setRotateModalOpen(false)}
            sourceBytes={pdfBytes}
            totalPages={totalPages}
            currentPage={currentPage}
            onRotated={(nextBytes, summary) => {
              updateTabBinaryBuffer(activeTab.id, nextBytes, true);
              addToast("success", "Đã xoay trang PDF", summary);
            }}
          />
        </>
      )}
    </div>
  );
}
