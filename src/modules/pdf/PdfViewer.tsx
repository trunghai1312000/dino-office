import { useEffect, useRef, useState } from "react";
import * as pdfjsLib from "pdfjs-dist";
import pdfWorkerUrl from "pdfjs-dist/build/pdf.worker.min.mjs?url";
import { Loader2 } from "lucide-react";
import {
  PdfSignatureOverlay,
  type SignatureDraft,
  type SignaturePlacement,
} from "@/modules/pdf/PdfSignatureOverlay";
import {
  PdfInteractiveOverlay,
} from "@/modules/pdf/features/PdfInteractiveOverlay";
import type {
  PdfFormFieldDraft,
  PdfInkStroke,
  PdfMarkupAnnotation,
  PdfRedactionRect,
  PdfStickyNote,
  PdfToolMode,
} from "@/modules/pdf/features/pdfAnnotationsEngine";
import type { PdfMeasureUnit } from "@/modules/pdf/features/pdfProEngine";

// Strictly local bundled worker — ZERO CDN usage (offline 100%)
pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

export interface HighlightRect {
  left: number;
  top: number;
  width: number;
  height: number;
  isCurrent: boolean;
}

interface ThumbnailItemProps {
  pdfDoc: pdfjsLib.PDFDocumentProxy;
  pageNumber: number;
  isActive: boolean;
  viewRotation: number;
  nightMode: boolean;
  onSelect: (page: number) => void;
}

function ThumbnailItem({
  pdfDoc,
  pageNumber,
  isActive,
  viewRotation,
  nightMode,
  onSelect,
}: ThumbnailItemProps) {
  const containerRef = useRef<HTMLButtonElement | null>(null);
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const [isVisible, setIsVisible] = useState(pageNumber <= 6);

  useEffect(() => {
    const el = containerRef.current;
    if (!el || isVisible) return;

    const observer = new IntersectionObserver(
      (entries) => {
        if (entries.some((entry) => entry.isIntersecting)) {
          setIsVisible(true);
          observer.disconnect();
        }
      },
      { rootMargin: "200px" }
    );
    observer.observe(el);
    return () => observer.disconnect();
  }, [isVisible]);

  useEffect(() => {
    if (!isVisible) return;
    let cancelled = false;
    let renderTask: pdfjsLib.RenderTask | null = null;

    const renderThumb = async () => {
      try {
        const page = await pdfDoc.getPage(pageNumber);
        if (cancelled) return;

        const baseRotation = page.rotate || 0;
        const totalRotation = (baseRotation + viewRotation) % 360;
        const baseViewport = page.getViewport({ scale: 1, rotation: totalRotation });
        const thumbWidth = 128;
        const scale = thumbWidth / baseViewport.width;
        const viewport = page.getViewport({ scale, rotation: totalRotation });

        const canvas = canvasRef.current;
        if (!canvas || cancelled) return;
        const ctx = canvas.getContext("2d");
        if (!ctx) return;

        canvas.width = Math.ceil(viewport.width);
        canvas.height = Math.ceil(viewport.height);

        renderTask = page.render({ canvasContext: ctx, viewport });
        await renderTask.promise;
      } catch (err) {
        if (
          err &&
          typeof err === "object" &&
          "name" in err &&
          (err as { name: string }).name === "RenderingCancelledException"
        ) {
          return;
        }
      }
    };

    void renderThumb();
    return () => {
      cancelled = true;
      if (renderTask) {
        try {
          renderTask.cancel();
        } catch {
          // Ignore already completed render task
        }
      }
    };
  }, [pdfDoc, pageNumber, isVisible, viewRotation]);

  useEffect(() => {
    if (isActive && containerRef.current) {
      containerRef.current.scrollIntoView({ block: "nearest", behavior: "smooth" });
    }
  }, [isActive]);

  return (
    <button
      ref={containerRef}
      type="button"
      onClick={() => onSelect(pageNumber)}
      className={`w-full rounded-lg border p-1.5 flex flex-col items-center gap-1.5 transition-colors ${
        isActive
          ? "bg-white border-workspace-primary ring-1 ring-workspace-primary/30 shadow-sm"
          : "bg-white/75 border-slate-200 hover:border-slate-300"
      }`}
    >
      <div className="w-full min-h-[120px] rounded-sm bg-slate-50 border border-slate-100 flex items-center justify-center overflow-hidden">
        <canvas
          ref={canvasRef}
          className="max-w-full h-auto block"
          style={{
            filter: nightMode ? "invert(0.88) hue-rotate(180deg)" : undefined,
          }}
          aria-label={`Xem trước trang ${pageNumber}`}
        />
      </div>
      <span
        className={`text-[11px] font-medium tabular-nums ${
          isActive ? "text-workspace-primary" : "text-workspace-muted"
        }`}
      >
        Trang {pageNumber}
      </span>
    </button>
  );
}

export interface PdfViewerOverlayProps {
  tool: PdfToolMode;
  color: string;
  strokeWidth: number;
  measureScaleRatio: number;
  measureUnit: PdfMeasureUnit;
  markups: PdfMarkupAnnotation[];
  strokes: PdfInkStroke[];
  notes: PdfStickyNote[];
  redactions: PdfRedactionRect[];
  formDrafts: PdfFormFieldDraft[];
  onAddMarkup: (item: PdfMarkupAnnotation) => void;
  onAddStroke: (stroke: PdfInkStroke) => void;
  onEraseStrokeIds: (ids: string[]) => void;
  onAddNote: (note: PdfStickyNote) => void;
  onSelectNote: (id: string) => void;
  onAddRedaction: (rect: PdfRedactionRect) => void;
  onAddFormDraft: (field: PdfFormFieldDraft) => void;
}

interface PdfViewerProps {
  pdfDoc: pdfjsLib.PDFDocumentProxy;
  currentPage: number;
  zoomPercent: number;
  viewRotation: number;
  nightMode?: boolean;
  searchQuery: string;
  activeMatchIndexOnPage: number | null;
  signatureDraft: SignatureDraft | null;
  isApplyingSignature: boolean;
  overlayProps?: PdfViewerOverlayProps;
  onSelectPage: (page: number) => void;
  onApplySignature: (placement: SignaturePlacement) => void;
  onChangeSignatureImage: () => void;
  onCancelSignature: () => void;
}

export function PdfViewer({
  pdfDoc,
  currentPage,
  zoomPercent,
  viewRotation,
  nightMode = false,
  searchQuery,
  activeMatchIndexOnPage,
  signatureDraft,
  isApplyingSignature,
  overlayProps,
  onSelectPage,
  onApplySignature,
  onChangeSignatureImage,
  onCancelSignature,
}: PdfViewerProps) {
  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const [pageSize, setPageSize] = useState({ width: 0, height: 0 });
  const [pageWidthPt, setPageWidthPt] = useState(595.28);
  const [isRendering, setIsRendering] = useState(false);
  const [highlights, setHighlights] = useState<HighlightRect[]>([]);

  const pageNumbers = Array.from({ length: pdfDoc.numPages }, (_, i) => i + 1);

  useEffect(() => {
    let cancelled = false;
    let renderTask: pdfjsLib.RenderTask | null = null;

    const renderMainPage = async () => {
      setIsRendering(true);
      setHighlights([]);
      try {
        const page = await pdfDoc.getPage(currentPage);
        if (cancelled) return;

        const baseRotation = page.rotate || 0;
        const totalRotation = (baseRotation + viewRotation) % 360;
        const baseViewport = page.getViewport({ scale: 1, rotation: totalRotation });
        setPageWidthPt(baseViewport.width);
        const scale = zoomPercent / 100;
        const viewport = page.getViewport({ scale, rotation: totalRotation });
        const dpr = Math.min(window.devicePixelRatio || 1, 2);

        const canvas = canvasRef.current;
        if (!canvas || cancelled) return;
        const ctx = canvas.getContext("2d");
        if (!ctx) return;

        canvas.width = Math.ceil(viewport.width * dpr);
        canvas.height = Math.ceil(viewport.height * dpr);
        canvas.style.width = `${viewport.width}px`;
        canvas.style.height = `${viewport.height}px`;

        ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
        setPageSize({ width: viewport.width, height: viewport.height });

        renderTask = page.render({ canvasContext: ctx, viewport });
        await renderTask.promise;

        // Compute search match highlight rectangles over the active page
        const normalizedQuery = searchQuery.trim().toLowerCase();
        if (normalizedQuery && !cancelled) {
          const textContent = await page.getTextContent();
          if (cancelled) return;

          const rects: HighlightRect[] = [];
          let matchCounter = 0;

          for (const item of textContent.items) {
            if (!("str" in item) || !item.str) continue;
            const lowerStr = item.str.toLowerCase();
            if (!lowerStr.includes(normalizedQuery)) continue;

            const tx = pdfjsLib.Util.transform(viewport.transform, item.transform);
            const fontHeight = Math.hypot(tx[2], tx[3]) || Math.abs(item.height * scale) || 12;
            const itemWidth = Math.max(8, (item.width || 0) * scale);

            let pos = 0;
            while (pos < lowerStr.length) {
              const found = lowerStr.indexOf(normalizedQuery, pos);
              if (found === -1) break;

              const startRatio = found / lowerStr.length;
              const widthRatio = normalizedQuery.length / lowerStr.length;
              rects.push({
                left: tx[4] + itemWidth * startRatio,
                top: tx[5] - fontHeight,
                width: Math.max(6, itemWidth * widthRatio),
                height: fontHeight * 1.15,
                isCurrent: activeMatchIndexOnPage === matchCounter,
              });
              matchCounter += 1;
              pos = found + normalizedQuery.length;
            }
          }

          if (!cancelled) {
            setHighlights(rects);
          }
        }
      } catch (err) {
        if (
          err &&
          typeof err === "object" &&
          "name" in err &&
          (err as { name: string }).name === "RenderingCancelledException"
        ) {
          return;
        }
      } finally {
        if (!cancelled) {
          setIsRendering(false);
        }
      }
    };

    void renderMainPage();

    return () => {
      cancelled = true;
      if (renderTask) {
        try {
          renderTask.cancel();
        } catch {
          // Ignore already completed render task
        }
      }
    };
  }, [
    pdfDoc,
    currentPage,
    zoomPercent,
    viewRotation,
    searchQuery,
    activeMatchIndexOnPage,
  ]);

  return (
    <div className="flex-1 flex min-h-0 overflow-hidden">
      {/* Left Thumbnail Rail */}
      <aside className="no-print hidden md:flex w-44 shrink-0 flex-col bg-slate-100/75 border-r border-workspace-border p-2.5 gap-2 overflow-y-auto">
        <div className="px-1 flex items-center justify-between">
          <span className="text-[10px] font-semibold uppercase tracking-wider text-slate-400">
            Trang thu nhỏ
          </span>
          <span className="text-[10px] font-semibold text-slate-400 tabular-nums">
            {pdfDoc.numPages}
          </span>
        </div>
        {pageNumbers.map((pageNum) => (
          <ThumbnailItem
            key={pageNum}
            pdfDoc={pdfDoc}
            pageNumber={pageNum}
            isActive={pageNum === currentPage}
            viewRotation={viewRotation}
            nightMode={nightMode}
            onSelect={onSelectPage}
          />
        ))}
      </aside>

      {/* Main Scrollable Canvas Viewport */}
      <div
        className={`flex-1 overflow-auto p-6 flex items-start justify-center transition-colors ${
          nightMode ? "bg-slate-900" : "bg-workspace-bg"
        }`}
      >
        <div
          className="vn-pdf-paper relative bg-white shadow-sheet border border-workspace-border shrink-0"
          style={
            pageSize.width > 0
              ? { width: `${pageSize.width}px`, height: `${pageSize.height}px` }
              : undefined
          }
        >
          <canvas
            ref={canvasRef}
            className="block"
            style={{
              filter: nightMode ? "invert(0.88) hue-rotate(180deg)" : undefined,
            }}
          />

          {/* Interactive Phase 3 Overlay (annotations, ink, notes, redactions, forms, measure) */}
          {overlayProps && pageSize.width > 0 && pageSize.height > 0 && (
            <PdfInteractiveOverlay
              pageNumber={currentPage}
              pageWidthPx={pageSize.width}
              pageHeightPx={pageSize.height}
              pageWidthPt={pageWidthPt}
              {...overlayProps}
            />
          )}

          {/* Search Highlights Overlay */}
          {highlights.length > 0 && (
            <div className="absolute inset-0 pointer-events-none z-10">
              {highlights.map((rect, idx) => (
                <div
                  key={idx}
                  style={{
                    left: `${rect.left}px`,
                    top: `${rect.top}px`,
                    width: `${rect.width}px`,
                    height: `${rect.height}px`,
                  }}
                  className={`absolute rounded-[2px] ${
                    rect.isCurrent
                      ? "bg-amber-400/55 ring-1 ring-amber-600"
                      : "bg-yellow-300/40"
                  }`}
                />
              ))}
            </div>
          )}

          {/* Signature Placement Overlay */}
          {signatureDraft && pageSize.width > 0 && pageSize.height > 0 && (
            <PdfSignatureOverlay
              signature={signatureDraft}
              pageNumber={currentPage}
              containerWidth={pageSize.width}
              containerHeight={pageSize.height}
              isApplying={isApplyingSignature}
              onApply={onApplySignature}
              onChangeImage={onChangeSignatureImage}
              onCancel={onCancelSignature}
            />
          )}

          {isRendering && (
            <div className="absolute top-2 right-2 z-30 inline-flex items-center gap-1.5 px-2 py-1 rounded-md bg-white/90 border border-slate-200 shadow-sm text-[11px] text-workspace-muted">
              <Loader2 className="w-3 h-3 animate-spin text-workspace-primary" />
              Đang hiển thị...
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
