import { useCallback, useEffect, useState } from "react";
import * as pdfjsLib from "pdfjs-dist";
import pdfWorkerUrl from "pdfjs-dist/build/pdf.worker.min.mjs?url";
import {
  AlertTriangle,
  FileSearch,
  FolderOpen,
  Loader2,
  Merge,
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
import { PdfRibbon } from "@/modules/pdf/features/PdfRibbon";
import { SignatureDialog } from "@/modules/pdf/features/SignatureDialog";
import {
  BatesDialog,
  CropPagesDialog,
  MeasureScaleDialog,
  PdfConvertDialog,
  PdfPropertiesDialog,
  StampWatermarkDialog,
  type PdfConvertDialogSubmitOpts,
} from "@/modules/pdf/features/PdfProDialogs";
import {
  PdfAttachmentsPanel,
  PdfCommentsPanel,
  PdfComparePanel,
  PdfFormPanel,
} from "@/modules/pdf/features/PdfSidePanels";
import {
  burnAllPdfOverlays,
  readPdfAcroFormFields,
  savePdfAcroFormValues,
  scanSensitivePatternsInPdf,
  type ExistingAcroField,
  type PdfFormFieldDraft,
  type PdfInkStroke,
  type PdfMarkupAnnotation,
  type PdfRedactionRect,
  type PdfStickyNote,
  type PdfToolMode,
} from "@/modules/pdf/features/pdfAnnotationsEngine";
import {
  convertPdfToDocxDetailed,
  convertPdfToXlsxDetailed,
  extractPdfPageLines,
  type PdfConvertProgress,
  type PdfConvertStats,
} from "@/modules/pdf/features/pdfConvertEngine";
import { nextPdfItemId } from "@/modules/pdf/features/pdfAnnotationsEngine";
import {
  applyBatesNumbering,
  applyStampWatermarkHf,
  attachFileToPdf,
  compareTwoPdfsText,
  cropPdfPages,
  readPdfMetadata,
  updatePdfMetadata,
  type PdfMeasureUnit,
  type PdfMetadataInfo,
  type PdfPageDiffResult,
} from "@/modules/pdf/features/pdfProEngine";
import {
  embedSignatureImage,
  parsePageRanges,
} from "@/modules/pdf/pdfService";
import { getTabBuffer, setTabBuffer } from "@/services/documentBufferStore";
import {
  buildErrorMessage,
  getFileNameFromPath,
  readBytesFromDisk,
  saveBytesToNewPath,
} from "@/services/fileService";
import {
  registerAiModuleBridge,
  unregisterAiModuleBridge,
} from "@/services/aiWorkspaceBridge";
import { useAppStore } from "@/store/useAppStore";

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

interface SearchMatch {
  pageNumber: number;
  indexOnPage: number;
}

function formatConvertStatsVi(stats: PdfConvertStats): string {
  const parts: string[] = [];
  if (stats.digitalPages > 0) parts.push(`${stats.digitalPages} trang chữ`);
  if (stats.ocrPages > 0) {
    parts.push(`${stats.ocrPages} trang nhận diện chữ`);
  }
  if (stats.imageFallbackPages > 0) {
    parts.push(`${stats.imageFallbackPages} trang ảnh`);
  }
  if (stats.emptyPages > 0) parts.push(`${stats.emptyPages} trang trống`);
  return parts.length > 0 ? parts.join(" · ") : `${stats.totalPages} trang`;
}

export default function PdfModule() {
  const openTabs = useAppStore((s) => s.openTabs);
  const activeTabId = useAppStore((s) => s.activeTabId);
  const tabBufferVersions = useAppStore((s) => s.tabBufferVersions);
  const openFromDisk = useAppStore((s) => s.openFromDisk);
  const updateTabBinaryBuffer = useAppStore((s) => s.updateTabBinaryBuffer);
  const openBufferAsDocxTab = useAppStore((s) => s.openBufferAsDocxTab);
  const settings = useAppStore((s) => s.settings);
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
  const [hasNoTextLayer, setHasNoTextLayer] = useState(false);

  // View & Phase 3 annotation / form / pro states
  const [nightMode, setNightMode] = useState(false);
  const [tool, setTool] = useState<PdfToolMode>("select");
  const [color, setColor] = useState("#FACC15");
  const [strokeWidth] = useState(2.5);
  const [markups, setMarkups] = useState<PdfMarkupAnnotation[]>([]);
  const [strokes, setStrokes] = useState<PdfInkStroke[]>([]);
  const [notes, setNotes] = useState<PdfStickyNote[]>([]);
  const [selectedNoteId, setSelectedNoteId] = useState<string | null>(null);
  const [redactions, setRedactions] = useState<PdfRedactionRect[]>([]);
  const [formDrafts, setFormDrafts] = useState<PdfFormFieldDraft[]>([]);
  const [existingAcroFields, setExistingAcroFields] = useState<ExistingAcroField[]>([]);
  const [acroUpdates, setAcroUpdates] = useState<
    Record<string, { value?: string; checked?: boolean }>
  >({});
  const [measureScaleRatio, setMeasureScaleRatio] = useState(1);
  const [measureUnit, setMeasureUnit] = useState<PdfMeasureUnit>("mm");
  const [attachments, setAttachments] = useState<Array<{ name: string; size: number }>>([]);
  const [compareResults, setCompareResults] = useState<PdfPageDiffResult[]>([]);
  const [comparing, setComparing] = useState(false);

  // Side panel visibility
  const [commentsOpen, setCommentsOpen] = useState(false);
  const [formsOpen, setFormsOpen] = useState(false);
  const [compareOpen, setCompareOpen] = useState(false);
  const [attachmentsOpen, setAttachmentsOpen] = useState(false);

  // Modals & signature state
  const [mergeModalOpen, setMergeModalOpen] = useState(false);
  const [splitModalOpen, setSplitModalOpen] = useState(false);
  const [rotateModalOpen, setRotateModalOpen] = useState(false);
  const [signatureDialogOpen, setSignatureDialogOpen] = useState(false);
  const [signatureDraft, setSignatureDraft] = useState<SignatureDraft | null>(
    null
  );
  const [isApplyingSignature, setIsApplyingSignature] = useState(false);
  const [stampOpen, setStampOpen] = useState(false);
  const [batesOpen, setBatesOpen] = useState(false);
  const [cropOpen, setCropOpen] = useState(false);
  const [measureScaleOpen, setMeasureScaleOpen] = useState(false);
  const [propertiesOpen, setPropertiesOpen] = useState(false);
  const [pdfMeta, setPdfMeta] = useState<PdfMetadataInfo | null>(null);
  const [convertTarget, setConvertTarget] = useState<"docx" | "xlsx" | null>(
    null
  );
  const [convertProgress, setConvertProgress] =
    useState<PdfConvertProgress | null>(null);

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

  // Reset page, search & transient overlays when switching between different tabs
  useEffect(() => {
    setCurrentPage(1);
    setPageInput("1");
    setViewRotation(0);
    setSearchQuery("");
    setSearchMatches([]);
    setActiveMatchIdx(-1);
    setHasNoTextLayer(false);
    setSignatureDraft(null);
    setTool("select");
    setMarkups([]);
    setStrokes([]);
    setNotes([]);
    setSelectedNoteId(null);
    setRedactions([]);
    setFormDrafts([]);
    setExistingAcroFields([]);
    setAcroUpdates({});
    setAttachments([]);
    setCompareResults([]);
  }, [activeTab?.id]);

  // Load existing AcroForm fields when Form panel opens or PDF bytes update
  useEffect(() => {
    if (!formsOpen || !pdfBytes) return;
    let cancelled = false;
    void readPdfAcroFormFields(pdfBytes)
      .then((fields) => {
        if (!cancelled) setExistingAcroFields(fields);
      })
      .catch(() => {
        if (!cancelled) setExistingAcroFields([]);
      });
    return () => {
      cancelled = true;
    };
  }, [formsOpen, pdfBytes]);

  // Load PDF metadata when Properties dialog opens
  useEffect(() => {
    if (!propertiesOpen || !pdfBytes) return;
    let cancelled = false;
    void readPdfMetadata(pdfBytes)
      .then((meta) => {
        if (!cancelled) setPdfMeta(meta);
      })
      .catch(() => {
        if (!cancelled) setPdfMeta(null);
      });
    return () => {
      cancelled = true;
    };
  }, [propertiesOpen, pdfBytes]);

  // Keep page input synchronized
  useEffect(() => {
    setPageInput(String(currentPage));
  }, [currentPage]);

  // Register live Local AI bridge for PDF (summarize current page, jump page, add sticky note)
  useEffect(() => {
    if (!pdfDoc || !activeTab) return;
    registerAiModuleBridge({
      moduleType: "pdf",
      getContext: async () => {
        let pageText = "";
        try {
          const lines = await extractPdfPageLines(pdfDoc, currentPage);
          pageText = lines.map((l) => l.text).join("\n");
        } catch {
          pageText = "";
        }
        return {
          moduleType: "pdf",
          title: activeTab.title,
          summary: `Đang xem trang ${currentPage}/${pdfDoc.numPages}\n${pageText || "(Trang scan/ảnh chưa có lớp văn bản)"}`.slice(
            0,
            3500
          ),
        };
      },
      executeAction: async (action) => {
        if (action.type === "pdf_jump_page") {
          const p = Math.max(1, Math.min(pdfDoc.numPages, action.page));
          setCurrentPage(p);
          return { ok: true, message: `Đã chuyển đến trang ${p}.` };
        }
        if (action.type === "pdf_add_note") {
          const noteId = nextPdfItemId("note");
          setNotes((prev) => [
            ...prev,
            {
              id: noteId,
              page: currentPage,
              xPct: 0.78,
              yPct: 0.14,
              author: "Trợ lý AI",
              text: action.text,
              resolved: false,
              createdAt: new Date().toISOString(),
            },
          ]);
          setSelectedNoteId(noteId);
          setCommentsOpen(true);
          return { ok: true, message: `Đã ghim ghi chú lên trang ${currentPage}.` };
        }
        return { ok: false, message: "Thao tác không phù hợp với module PDF." };
      },
    });
    return () => unregisterAiModuleBridge("pdf");
  }, [pdfDoc, activeTab?.id, activeTab?.title, currentPage]);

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
      return;
    }

    const timer = window.setTimeout(async () => {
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
        return;
      }

      const target = e.target as HTMLElement | null;
      const isTyping =
        target &&
        (target.tagName === "INPUT" ||
          target.tagName === "TEXTAREA" ||
          target.tagName === "SELECT" ||
          target.isContentEditable);
      if (
        isTyping ||
        !pdfDoc ||
        mergeModalOpen ||
        splitModalOpen ||
        rotateModalOpen ||
        signatureDialogOpen ||
        stampOpen ||
        batesOpen ||
        cropOpen ||
        measureScaleOpen ||
        propertiesOpen ||
        convertTarget !== null
      ) {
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
  }, [
    pdfDoc,
    mergeModalOpen,
    splitModalOpen,
    rotateModalOpen,
    signatureDialogOpen,
    stampOpen,
    batesOpen,
    cropOpen,
    measureScaleOpen,
    propertiesOpen,
    convertTarget,
  ]);

  const handlePageJumpSubmit = (e?: React.FormEvent) => {
    e?.preventDefault();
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

  const handleOpenSignatureDialog = () => {
    setTool("select");
    setSignatureDialogOpen(true);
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
        "Đã chèn chữ ký",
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

  const overlayCount =
    markups.length + strokes.length + redactions.length + formDrafts.length;

  const handleBurnOverlays = async () => {
    if (!activeTab || !pdfBytes || overlayCount === 0) return;
    try {
      const nextBytes = await burnAllPdfOverlays(pdfBytes, {
        markups,
        strokes,
        redactions,
        newFormFields: formDrafts,
      });
      updateTabBinaryBuffer(activeTab.id, nextBytes, true);
      setMarkups([]);
      setStrokes([]);
      setRedactions([]);
      setFormDrafts([]);
      setTool("select");
      addToast(
        "success",
        "Đã ghi cứng vào PDF",
        "Chú thích, nét vẽ, vùng bôi đen và biểu mẫu đã được ghi vĩnh viễn vào tệp."
      );
    } catch (error) {
      addToast(
        "danger",
        "Ghi lớp vẽ thất bại",
        buildErrorMessage(error, "Không thể ghi các chú thích vào PDF.")
      );
    }
  };

  const handleAutoScanRedact = async () => {
    if (!pdfDoc) return;
    try {
      const found = await scanSensitivePatternsInPdf(pdfDoc, {
        cccd: true,
        phone: true,
        email: true,
        date: true,
      });
      if (found.length === 0) {
        addToast(
          "info",
          "Không tìm thấy dữ liệu nhạy cảm",
          "Không phát hiện CCCD/CMND, SĐT, Email hoặc ngày tháng trong lớp văn bản."
        );
        return;
      }
      setRedactions((prev) => [...prev, ...found]);
      setTool("redact");
      addToast(
        "success",
        `Đã khoanh ${found.length} vị trí`,
        "Kiểm tra lại các khung đỏ rồi bấm \"Đốt vĩnh viễn\" để bôi đen."
      );
    } catch (error) {
      addToast(
        "danger",
        "Quét dữ liệu thất bại",
        buildErrorMessage(error, "Không thể quét văn bản trong PDF.")
      );
    }
  };

  const handleSaveForms = async () => {
    if (!activeTab || !pdfBytes) return;
    try {
      const nextBytes = await savePdfAcroFormValues(
        pdfBytes,
        acroUpdates,
        formDrafts
      );
      updateTabBinaryBuffer(activeTab.id, nextBytes, true);
      setFormDrafts([]);
      setAcroUpdates({});
      addToast(
        "success",
        "Đã lưu biểu mẫu",
        "Giá trị biểu mẫu và trường mới đã được ghi vào PDF."
      );
    } catch (error) {
      addToast(
        "danger",
        "Lưu biểu mẫu thất bại",
        buildErrorMessage(error, "Không thể ghi dữ liệu biểu mẫu vào PDF.")
      );
    }
  };

  const handleApplyStamp = async (opts: {
    kind: "stamp" | "watermark" | "header" | "footer";
    text: string;
    color: string;
    opacity: number;
    pageNumbers?: number[];
    includePageNumber: boolean;
  }) => {
    if (!activeTab || !pdfBytes) return;
    try {
      const nextBytes = await applyStampWatermarkHf(pdfBytes, opts);
      updateTabBinaryBuffer(activeTab.id, nextBytes, true);
      addToast("success", "Đã áp dụng", "Đã chèn vào tài liệu PDF.");
    } catch (error) {
      addToast(
        "danger",
        "Không thể áp dụng",
        buildErrorMessage(error, "Lỗi khi đóng dấu / chèn watermark.")
      );
    }
  };

  const handleApplyBates = async (opts: {
    prefix: string;
    startNumber: number;
    digits: number;
    suffix: string;
    corner: "top-left" | "top-right" | "bottom-left" | "bottom-right";
  }) => {
    if (!activeTab || !pdfBytes) return;
    try {
      const nextBytes = await applyBatesNumbering(pdfBytes, opts);
      updateTabBinaryBuffer(activeTab.id, nextBytes, true);
      addToast("success", "Đã đánh số Bates", `Áp dụng cho ${totalPages} trang.`);
    } catch (error) {
      addToast(
        "danger",
        "Đánh số Bates thất bại",
        buildErrorMessage(error, "Không thể đánh số trang.")
      );
    }
  };

  const handleApplyCrop = async (opts: {
    topMm: number;
    bottomMm: number;
    leftMm: number;
    rightMm: number;
  }) => {
    if (!activeTab || !pdfBytes) return;
    try {
      const nextBytes = await cropPdfPages(pdfBytes, opts);
      updateTabBinaryBuffer(activeTab.id, nextBytes, true);
      addToast("success", "Đã cắt lề trang", "Đã cập nhật khung cắt cho các trang PDF.");
    } catch (error) {
      addToast(
        "danger",
        "Cắt lề thất bại",
        buildErrorMessage(error, "Không thể cắt lề trang PDF.")
      );
    }
  };

  const handleSaveMetadata = async (
    meta: Partial<PdfMetadataInfo>,
    sanitize = false
  ) => {
    if (!activeTab || !pdfBytes) return;
    try {
      const nextBytes = await updatePdfMetadata(pdfBytes, meta, sanitize);
      updateTabBinaryBuffer(activeTab.id, nextBytes, true);
      addToast(
        "success",
        sanitize ? "Đã xóa thông tin cá nhân" : "Đã lưu siêu dữ liệu",
        sanitize
          ? "Tiêu đề, tác giả, chủ đề và từ khóa đã được làm sạch."
          : "Đã cập nhật thuộc tính PDF."
      );
    } catch (error) {
      addToast(
        "danger",
        "Cập nhật siêu dữ liệu thất bại",
        buildErrorMessage(error, "Không thể lưu thuộc tính PDF.")
      );
    }
  };

  const handleAttachFile = async (file: File) => {
    if (!activeTab || !pdfBytes) return;
    try {
      const buf = new Uint8Array(await file.arrayBuffer());
      const nextBytes = await attachFileToPdf(pdfBytes, {
        name: file.name,
        bytes: buf,
        mimeType: file.type || "application/octet-stream",
      });
      updateTabBinaryBuffer(activeTab.id, nextBytes, true);
      setAttachments((prev) => [...prev, { name: file.name, size: file.size }]);
      addToast("success", "Đã nhúng tệp đính kèm", file.name);
    } catch (error) {
      addToast(
        "danger",
        "Nhúng tệp thất bại",
        buildErrorMessage(error, "Không thể đính kèm tệp vào PDF.")
      );
    }
  };

  const handlePickCompareFile = async (file: File) => {
    if (!pdfDoc) return;
    setComparing(true);
    let docB: pdfjsLib.PDFDocumentProxy | null = null;
    try {
      const buf = new Uint8Array(await file.arrayBuffer());
      docB = await pdfjsLib.getDocument({
        data: buf.slice(),
        isEvalSupported: false,
        useSystemFonts: true,
      }).promise;
      const results = await compareTwoPdfsText(pdfDoc, docB);
      setCompareResults(results);
      const changed = results.filter((r) => r.hasChanges).length;
      addToast(
        "info",
        "Hoàn tất so sánh PDF",
        changed > 0
          ? `Có thay đổi ở ${changed}/${results.length} trang.`
          : "Hai tệp PDF có nội dung văn bản giống nhau."
      );
    } catch (error) {
      addToast(
        "danger",
        "So sánh PDF thất bại",
        buildErrorMessage(error, "Không thể đọc tệp PDF thứ hai.")
      );
    } finally {
      if (docB) {
        try {
          await docB.destroy();
        } catch {
          // Ignore destroy errors
        }
      }
      setComparing(false);
    }
  };

  const handleConvert = async (
    opts: PdfConvertDialogSubmitOpts
  ): Promise<boolean> => {
    if (!pdfDoc || !activeTab || !convertTarget) return false;
    let pageNumbers: number[] | undefined;
    if (opts.rangeExpr.trim()) {
      const parsed = parsePageRanges(opts.rangeExpr, totalPages);
      if (parsed.error || parsed.pages.length === 0) {
        addToast(
          "danger",
          "Khoảng trang không hợp lệ",
          parsed.error || "Vui lòng kiểm tra lại khoảng trang."
        );
        return false;
      }
      pageNumbers = parsed.pages;
    }

    const baseName = activeTab.title.replace(/\.pdf$/i, "") || "tai-lieu";
    const commonOpts = {
      pageNumbers,
      enableOcr: opts.enableOcr,
      forceOcr: opts.forceOcr,
      ocrLang: opts.ocrLang,
      ocrEngine: opts.ocrEngine,
      enablePostProcess: opts.enablePostProcess,
      enableAiPolish: opts.enableAiPolish,
      embedScanImageFallback: opts.embedScanImageFallback,
      mergeSheets: opts.mergeSheets,
      onProgress: (p: PdfConvertProgress) => setConvertProgress(p),
    };

    try {
      setConvertProgress({
        page: 1,
        total: pageNumbers?.length ?? totalPages,
        stage: "Đang khởi tạo chuyển đổi...",
        percent: 2,
      });

      if (convertTarget === "docx") {
        const { bytes, stats } = await convertPdfToDocxDetailed(pdfDoc, commonOpts);
        const fileName = `${baseName}.docx`;
        const saved = await saveBytesToNewPath(fileName, "docx", bytes, settings);
        if (saved && opts.openAfterConvert) {
          await openBufferAsDocxTab(
            bytes,
            saved.path,
            getFileNameFromPath(saved.path)
          );
        } else if (!saved && opts.openAfterConvert) {
          await openBufferAsDocxTab(bytes, null, fileName);
        }
        addToast(
          "success",
          saved ? `Đã xuất ${getFileNameFromPath(saved.path)}` : "Đã tạo tài liệu Word",
          formatConvertStatsVi(stats)
        );
        return true;
      }

      const { bytes, stats } = await convertPdfToXlsxDetailed(pdfDoc, commonOpts);
      const saved = await saveBytesToNewPath(
        `${baseName}.xlsx`,
        "xlsx",
        bytes,
        settings
      );
      if (!saved) return false;
      addToast(
        "success",
        `Đã xuất ${getFileNameFromPath(saved.path)}`,
        formatConvertStatsVi(stats)
      );
      return true;
    } catch (error) {
      addToast(
        "danger",
        "Chuyển đổi thất bại",
        buildErrorMessage(error, "Đã xảy ra lỗi khi chuyển đổi tệp.")
      );
      return false;
    } finally {
      setConvertProgress(null);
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
                : "Mở tệp .pdf từ máy tính để xem, tìm kiếm văn bản, chú thích, tách, xoay trang, ký tên hoặc gộp nhiều tệp PDF."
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
          <p className="text-xs font-medium">Đang tải tài liệu PDF...</p>
        </div>
      )}

      {/* Active PDF Ribbon + Viewer + Side Panels */}
      {hasLoadedPdf && pdfDoc && pdfBytes && activeTab && !isLoading && (
        <>
          <PdfRibbon
            currentPage={currentPage}
            totalPages={totalPages}
            pageInput={pageInput}
            zoomPercent={zoomPercent}
            nightMode={nightMode}
            tool={tool}
            color={color}
            overlayCount={overlayCount}
            redactionCount={redactions.length}
            noteCount={notes.length}
            searchOpen={searchOpen}
            searchQuery={searchQuery}
            searchCount={searchMatches.length}
            activeMatchIdx={activeMatchIdx}
            hasNoTextLayer={hasNoTextLayer}
            onChangePageInput={setPageInput}
            onSubmitPageJump={handlePageJumpSubmit}
            onStepPage={(delta) =>
              setCurrentPage((p) => Math.max(1, Math.min(totalPages, p + delta)))
            }
            onChangeZoom={setZoomPercent}
            onFitWidth={() => void handleFitWidth()}
            onRotateView={() => setViewRotation((r) => (r + 90) % 360)}
            onToggleNightMode={() => setNightMode((v) => !v)}
            onChangeTool={setTool}
            onChangeColor={setColor}
            onOpenSignatureDialog={handleOpenSignatureDialog}
            onBurnOverlays={() => void handleBurnOverlays()}
            onAutoScanRedact={() => void handleAutoScanRedact()}
            onClearOverlays={() => {
              setMarkups([]);
              setStrokes([]);
              setRedactions([]);
              setFormDrafts([]);
            }}
            onToggleComments={() => setCommentsOpen((v) => !v)}
            onToggleForms={() => setFormsOpen((v) => !v)}
            onToggleCompare={() => setCompareOpen((v) => !v)}
            onToggleAttachments={() => setAttachmentsOpen((v) => !v)}
            onOpenMerge={() => setMergeModalOpen(true)}
            onOpenSplit={() => setSplitModalOpen(true)}
            onOpenRotate={() => setRotateModalOpen(true)}
            onOpenConvertDocx={() => setConvertTarget("docx")}
            onOpenConvertXlsx={() => setConvertTarget("xlsx")}
            onOpenStamp={() => setStampOpen(true)}
            onOpenBates={() => setBatesOpen(true)}
            onOpenCrop={() => setCropOpen(true)}
            onOpenMeasureScale={() => setMeasureScaleOpen(true)}
            onOpenProperties={() => setPropertiesOpen(true)}
            onToggleSearch={(open) => {
              setSearchOpen(open);
              if (!open) setSearchQuery("");
            }}
            onChangeSearchQuery={setSearchQuery}
            onStepMatch={handleStepMatch}
          />

          {hasNoTextLayer && searchQuery.trim() && (
            <div className="no-print shrink-0 bg-amber-50 border-b border-amber-200 px-4 py-1.5 text-[11px] text-amber-800">
              Tệp PDF này không chứa lớp văn bản (có thể là bản quét/ảnh), nên không thể tìm kiếm chữ.
            </div>
          )}

          <div className="flex-1 flex min-h-0 overflow-hidden">
            <PdfViewer
              pdfDoc={pdfDoc}
              currentPage={currentPage}
              zoomPercent={zoomPercent}
              viewRotation={viewRotation}
              nightMode={nightMode}
              searchQuery={searchQuery}
              activeMatchIndexOnPage={activeMatchIndexOnPage}
              signatureDraft={signatureDraft}
              isApplyingSignature={isApplyingSignature}
              overlayProps={{
                tool,
                color,
                strokeWidth,
                measureScaleRatio,
                measureUnit,
                markups,
                strokes,
                notes,
                redactions,
                formDrafts,
                onAddMarkup: (item) => setMarkups((prev) => [...prev, item]),
                onAddStroke: (s) => setStrokes((prev) => [...prev, s]),
                onEraseStrokeIds: (ids) => {
                  const idSet = new Set(ids);
                  setStrokes((prev) => prev.filter((s) => !idSet.has(s.id)));
                },
                onAddNote: (note) => {
                  setNotes((prev) => [...prev, note]);
                  setSelectedNoteId(note.id);
                  setCommentsOpen(true);
                },
                onSelectNote: (id) => {
                  setSelectedNoteId(id);
                  setCommentsOpen(true);
                },
                onAddRedaction: (r) => setRedactions((prev) => [...prev, r]),
                onAddFormDraft: (f) => {
                  setFormDrafts((prev) => [...prev, f]);
                  setFormsOpen(true);
                },
              }}
              onSelectPage={setCurrentPage}
              onApplySignature={(placement) => void handleApplySignature(placement)}
              onChangeSignatureImage={handleOpenSignatureDialog}
              onCancelSignature={() => setSignatureDraft(null)}
            />

            <PdfCommentsPanel
              open={commentsOpen}
              notes={notes}
              selectedNoteId={selectedNoteId}
              onJumpPage={setCurrentPage}
              onUpdateNote={(id, patch) =>
                setNotes((prev) =>
                  prev.map((n) => (n.id === id ? { ...n, ...patch } : n))
                )
              }
              onDeleteNote={(id) =>
                setNotes((prev) => prev.filter((n) => n.id !== id))
              }
              onClose={() => setCommentsOpen(false)}
            />

            <PdfFormPanel
              open={formsOpen}
              existingFields={existingAcroFields}
              draftFields={formDrafts}
              updates={acroUpdates}
              onChangeUpdate={(name, patch) =>
                setAcroUpdates((prev) => ({
                  ...prev,
                  [name]: { ...prev[name], ...patch },
                }))
              }
              onUpdateDraft={(id, patch) =>
                setFormDrafts((prev) =>
                  prev.map((d) => (d.id === id ? { ...d, ...patch } : d))
                )
              }
              onDeleteDraft={(id) =>
                setFormDrafts((prev) => prev.filter((d) => d.id !== id))
              }
              onSaveForms={handleSaveForms}
              onClose={() => setFormsOpen(false)}
            />

            <PdfComparePanel
              open={compareOpen}
              results={compareResults}
              comparing={comparing}
              onPickCompareFile={handlePickCompareFile}
              onJumpPage={setCurrentPage}
              onClose={() => setCompareOpen(false)}
            />

            <PdfAttachmentsPanel
              open={attachmentsOpen}
              attachments={attachments}
              onAttachFile={handleAttachFile}
              onClose={() => setAttachmentsOpen(false)}
            />
          </div>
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
          <SignatureDialog
            open={signatureDialogOpen}
            onClose={() => setSignatureDialogOpen(false)}
            onConfirm={(draft) => setSignatureDraft(draft)}
          />
          <StampWatermarkDialog
            open={stampOpen}
            totalPages={totalPages}
            currentPage={currentPage}
            onClose={() => setStampOpen(false)}
            onApply={handleApplyStamp}
          />
          <BatesDialog
            open={batesOpen}
            onClose={() => setBatesOpen(false)}
            onApply={handleApplyBates}
          />
          <CropPagesDialog
            open={cropOpen}
            onClose={() => setCropOpen(false)}
            onApply={handleApplyCrop}
          />
          <MeasureScaleDialog
            open={measureScaleOpen}
            scaleRatio={measureScaleRatio}
            unit={measureUnit}
            onClose={() => setMeasureScaleOpen(false)}
            onApply={(ratio, u) => {
              setMeasureScaleRatio(ratio);
              setMeasureUnit(u);
              addToast(
                "info",
                "Đã cập nhật tỉ lệ đo",
                `1:${ratio} · đơn vị ${u}`
              );
            }}
          />
          <PdfPropertiesDialog
            open={propertiesOpen}
            meta={pdfMeta}
            onClose={() => setPropertiesOpen(false)}
            onSave={handleSaveMetadata}
          />
          {convertTarget && (
            <PdfConvertDialog
              open={true}
              target={convertTarget}
              totalPages={totalPages}
              progress={convertProgress}
              onClose={() => {
                setConvertProgress(null);
                setConvertTarget(null);
              }}
              onConvert={handleConvert}
            />
          )}
        </>
      )}
    </div>
  );
}
