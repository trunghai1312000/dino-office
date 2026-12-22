import { useRef, useState, type PointerEvent as ReactPointerEvent } from "react";
import {
  nextPdfItemId,
  type PdfFormFieldDraft,
  type PdfInkPoint,
  type PdfInkStroke,
  type PdfMarkupAnnotation,
  type PdfRedactionRect,
  type PdfStickyNote,
  type PdfToolMode,
} from "@/modules/pdf/features/pdfAnnotationsEngine";
import {
  formatMeasuredDistance,
  type PdfMeasureUnit,
} from "@/modules/pdf/features/pdfProEngine";

interface PdfInteractiveOverlayProps {
  pageNumber: number;
  pageWidthPx: number;
  pageHeightPx: number;
  pageWidthPt: number;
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

function buildInkPath(
  points: PdfInkPoint[],
  w: number,
  h: number
): string {
  if (points.length === 0) return "";
  const p0 = points[0]!;
  if (points.length === 1) {
    return `M ${(p0.xPct * w).toFixed(1)} ${(p0.yPct * h).toFixed(1)} l 0.1 0.1`;
  }
  let d = `M ${(p0.xPct * w).toFixed(1)} ${(p0.yPct * h).toFixed(1)}`;
  for (let i = 1; i < points.length; i++) {
    const p = points[i]!;
    d += ` L ${(p.xPct * w).toFixed(1)} ${(p.yPct * h).toFixed(1)}`;
  }
  return d;
}

export function PdfInteractiveOverlay({
  pageNumber,
  pageWidthPx,
  pageHeightPx,
  pageWidthPt,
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
  onAddMarkup,
  onAddStroke,
  onEraseStrokeIds,
  onAddNote,
  onSelectNote,
  onAddRedaction,
  onAddFormDraft,
}: PdfInteractiveOverlayProps) {
  const rootRef = useRef<HTMLDivElement>(null);
  const inkRef = useRef<PdfInkPoint[] | null>(null);
  const dragStartRef = useRef<{ x: number; y: number } | null>(null);
  const [liveInk, setLiveInk] = useState<PdfInkPoint[] | null>(null);
  const [liveRect, setLiveRect] = useState<{
    x: number;
    y: number;
    w: number;
    h: number;
  } | null>(null);
  const [liveLine, setLiveLine] = useState<{
    x1: number;
    y1: number;
    x2: number;
    y2: number;
  } | null>(null);
  const [lastMeasure, setLastMeasure] = useState<string | null>(null);

  if (pageWidthPx <= 0 || pageHeightPx <= 0) return null;

  const isInteractive = tool !== "select";
  const pageMarkups = markups.filter((m) => m.page === pageNumber);
  const pageStrokes = strokes.filter((s) => s.page === pageNumber);
  const pageNotes = notes.filter((n) => n.page === pageNumber);
  const pageRedactions = redactions.filter((r) => r.page === pageNumber);
  const pageForms = formDrafts.filter((f) => f.page === pageNumber);

  const localPct = (e: ReactPointerEvent<HTMLDivElement>) => {
    const r = rootRef.current!.getBoundingClientRect();
    const x = Math.max(0, Math.min(r.width, e.clientX - r.left));
    const y = Math.max(0, Math.min(r.height, e.clientY - r.top));
    return { x, y, xPct: x / r.width, yPct: y / r.height };
  };

  const eraseAt = (xPct: number, yPct: number) => {
    const tol = 0.02;
    const hitIds: string[] = [];
    for (const s of pageStrokes) {
      if (
        s.points.some(
          (p) => Math.hypot(p.xPct - xPct, p.yPct - yPct) <= tol
        )
      ) {
        hitIds.push(s.id);
      }
    }
    if (hitIds.length > 0) onEraseStrokeIds(hitIds);
  };

  const handleDown = (e: ReactPointerEvent<HTMLDivElement>) => {
    if (!isInteractive || e.button !== 0) return;
    e.preventDefault();
    e.stopPropagation();
    const pt = localPct(e);

    if (tool === "note") {
      onAddNote({
        id: nextPdfItemId("note"),
        page: pageNumber,
        xPct: pt.xPct,
        yPct: pt.yPct,
        author: "Người dùng",
        text: "Ghi chú mới...",
        resolved: false,
        createdAt: new Date().toISOString(),
      });
      return;
    }

    if (tool === "form-text" || tool === "form-checkbox") {
      const id = nextPdfItemId("field");
      onAddFormDraft({
        id,
        page: pageNumber,
        kind: tool === "form-text" ? "text" : "checkbox",
        name: tool === "form-text" ? `o_chu_${formDrafts.length + 1}` : `hop_chon_${formDrafts.length + 1}`,
        xPct: Math.min(0.85, pt.xPct),
        yPct: Math.min(0.92, pt.yPct),
        wPct: tool === "form-text" ? 0.22 : 0.032,
        hPct: tool === "form-text" ? 0.032 : 0.024,
        value: "",
        checked: false,
      });
      return;
    }

    e.currentTarget.setPointerCapture(e.pointerId);

    if (tool === "eraser") {
      eraseAt(pt.xPct, pt.yPct);
      dragStartRef.current = { x: pt.x, y: pt.y };
      return;
    }

    if (tool === "pen" || tool === "highlighter") {
      inkRef.current = [{ xPct: pt.xPct, yPct: pt.yPct }];
      setLiveInk([...inkRef.current]);
      return;
    }

    dragStartRef.current = { x: pt.x, y: pt.y };
    if (tool === "measure") {
      setLiveLine({ x1: pt.x, y1: pt.y, x2: pt.x, y2: pt.y });
    } else {
      setLiveRect({ x: pt.x, y: pt.y, w: 0, h: 0 });
    }
  };

  const handleMove = (e: ReactPointerEvent<HTMLDivElement>) => {
    const pt = localPct(e);
    if (tool === "eraser" && dragStartRef.current) {
      eraseAt(pt.xPct, pt.yPct);
      return;
    }
    if ((tool === "pen" || tool === "highlighter") && inkRef.current) {
      const prev = inkRef.current[inkRef.current.length - 1]!;
      if (Math.hypot((pt.xPct - prev.xPct) * pageWidthPx, (pt.yPct - prev.yPct) * pageHeightPx) >= 2) {
        inkRef.current.push({ xPct: pt.xPct, yPct: pt.yPct });
        setLiveInk([...inkRef.current]);
      }
      return;
    }
    if (!dragStartRef.current) return;
    if (tool === "measure") {
      setLiveLine({
        x1: dragStartRef.current.x,
        y1: dragStartRef.current.y,
        x2: pt.x,
        y2: pt.y,
      });
      setLastMeasure(
        formatMeasuredDistance(
          pt.x - dragStartRef.current.x,
          pt.y - dragStartRef.current.y,
          pageWidthPx,
          pageWidthPt,
          measureScaleRatio,
          measureUnit
        )
      );
    } else {
      setLiveRect({
        x: Math.min(dragStartRef.current.x, pt.x),
        y: Math.min(dragStartRef.current.y, pt.y),
        w: Math.abs(pt.x - dragStartRef.current.x),
        h: Math.abs(pt.y - dragStartRef.current.y),
      });
    }
  };

  const handleUp = () => {
    if ((tool === "pen" || tool === "highlighter") && inkRef.current) {
      onAddStroke({
        id: nextPdfItemId("ink"),
        page: pageNumber,
        kind: tool === "highlighter" ? "highlighter" : "pen",
        color,
        width: tool === "highlighter" ? Math.max(10, strokeWidth * 3) : strokeWidth,
        points: inkRef.current,
      });
      inkRef.current = null;
      setLiveInk(null);
      return;
    }

    if (liveRect && liveRect.w >= 6 && liveRect.h >= 4) {
      const payload = {
        xPct: liveRect.x / pageWidthPx,
        yPct: liveRect.y / pageHeightPx,
        wPct: liveRect.w / pageWidthPx,
        hPct: liveRect.h / pageHeightPx,
      };
      if (tool === "highlight" || tool === "underline" || tool === "strikeout") {
        onAddMarkup({
          id: nextPdfItemId("mk"),
          page: pageNumber,
          kind: tool,
          color,
          ...payload,
        });
      } else if (tool === "redact") {
        onAddRedaction({
          id: nextPdfItemId("red"),
          page: pageNumber,
          reason: "Thủ công",
          ...payload,
        });
      }
    }

    dragStartRef.current = null;
    setLiveRect(null);
  };

  return (
    <div
      ref={rootRef}
      style={{
        pointerEvents: isInteractive ? "auto" : "none",
        cursor:
          tool === "eraser"
            ? "cell"
            : tool === "note"
              ? "copy"
              : isInteractive
                ? "crosshair"
                : "default",
      }}
      className="absolute inset-0 z-10 select-none"
      onPointerDown={handleDown}
      onPointerMove={handleMove}
      onPointerUp={handleUp}
      onPointerCancel={() => {
        dragStartRef.current = null;
        inkRef.current = null;
        setLiveInk(null);
        setLiveRect(null);
      }}
    >
      {/* Committed markups, strokes, redactions, and measure preview */}
      <svg
        width={pageWidthPx}
        height={pageHeightPx}
        viewBox={`0 0 ${pageWidthPx} ${pageHeightPx}`}
        className="w-full h-full pointer-events-none"
      >
        {pageMarkups.map((m) => {
          const x = m.xPct * pageWidthPx;
          const y = m.yPct * pageHeightPx;
          const w = m.wPct * pageWidthPx;
          const h = m.hPct * pageHeightPx;
          if (m.kind === "highlight") {
            return (
              <rect
                key={m.id}
                x={x}
                y={y}
                width={w}
                height={h}
                fill={m.color}
                fillOpacity={0.35}
                style={{ mixBlendMode: "multiply" }}
              />
            );
          }
          const ly = m.kind === "underline" ? y + h : y + h / 2;
          return (
            <line
              key={m.id}
              x1={x}
              y1={ly}
              x2={x + w}
              y2={ly}
              stroke={m.color}
              strokeWidth={2}
            />
          );
        })}

        {pageStrokes.map((s) => (
          <path
            key={s.id}
            d={buildInkPath(s.points, pageWidthPx, pageHeightPx)}
            fill="none"
            stroke={s.color}
            strokeWidth={s.width}
            strokeLinecap="round"
            strokeLinejoin="round"
            strokeOpacity={s.kind === "highlighter" ? 0.35 : 1}
            style={s.kind === "highlighter" ? { mixBlendMode: "multiply" } : undefined}
          />
        ))}

        {liveInk && liveInk.length > 0 && (
          <path
            d={buildInkPath(liveInk, pageWidthPx, pageHeightPx)}
            fill="none"
            stroke={color}
            strokeWidth={tool === "highlighter" ? Math.max(10, strokeWidth * 3) : strokeWidth}
            strokeLinecap="round"
            strokeLinejoin="round"
            strokeOpacity={tool === "highlighter" ? 0.35 : 1}
          />
        )}

        {pageRedactions.map((r) => (
          <rect
            key={r.id}
            x={r.xPct * pageWidthPx}
            y={r.yPct * pageHeightPx}
            width={r.wPct * pageWidthPx}
            height={r.hPct * pageHeightPx}
            fill="rgba(15, 23, 42, 0.78)"
            stroke="#EF4444"
            strokeWidth={1.5}
            strokeDasharray="4 2"
          />
        ))}

        {liveRect && (
          <rect
            x={liveRect.x}
            y={liveRect.y}
            width={liveRect.w}
            height={liveRect.h}
            fill={tool === "redact" ? "rgba(239, 68, 68, 0.25)" : color}
            fillOpacity={tool === "redact" ? 1 : 0.28}
            stroke={tool === "redact" ? "#DC2626" : color}
            strokeWidth={1.5}
            strokeDasharray="4 2"
          />
        )}

        {liveLine && (
          <line
            x1={liveLine.x1}
            y1={liveLine.y1}
            x2={liveLine.x2}
            y2={liveLine.y2}
            stroke="#2563EB"
            strokeWidth={2}
          />
        )}
      </svg>

      {/* Sticky notes */}
      {pageNotes.map((n, idx) => (
        <button
          key={n.id}
          type="button"
          title={n.text}
          onPointerDown={(e) => e.stopPropagation()}
          onClick={(e) => {
            e.stopPropagation();
            onSelectNote(n.id);
          }}
          style={{
            left: `${n.xPct * 100}%`,
            top: `${n.yPct * 100}%`,
          }}
          className={`pointer-events-auto absolute -translate-x-1/2 -translate-y-1/2 w-6 h-6 rounded-full border-2 border-white shadow text-[10px] font-bold flex items-center justify-center ${
            n.resolved
              ? "bg-emerald-500 text-white"
              : "bg-amber-400 text-amber-950"
          }`}
        >
          {idx + 1}
        </button>
      ))}

      {/* Draft form field overlays */}
      {pageForms.map((f) => (
        <div
          key={f.id}
          style={{
            left: `${f.xPct * 100}%`,
            top: `${f.yPct * 100}%`,
            width: `${f.wPct * 100}%`,
            height: `${f.hPct * 100}%`,
          }}
          className="absolute border border-blue-500 bg-blue-50/60 rounded-sm px-1 flex items-center text-[10px] text-blue-900 pointer-events-none truncate"
        >
          {f.kind === "checkbox" ? (f.checked ? "☑" : "☐") : f.value || f.name}
        </div>
      ))}

      {/* Measurement badge */}
      {tool === "measure" && lastMeasure && (
        <div className="pointer-events-none absolute top-2 right-2 px-2.5 py-1 rounded-full bg-slate-900/90 text-white text-xs font-semibold tabular-nums shadow">
          Khoảng cách: {lastMeasure}
        </div>
      )}
    </div>
  );
}
