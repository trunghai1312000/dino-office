import { useEffect, useRef, useState, type PointerEvent as ReactPointerEvent } from "react";
import {
  DEFAULT_SHAPE_ATTRS,
  type DocxShapeAttrs,
  type DocxShapeType,
} from "@/modules/docx/ShapeNodeView";

/**
 * Ported from GenOffice `shape-draw.ts`: Word-parity drag-to-draw crosshair overlay.
 * Single click inserts the default shape size at that spot; dragging draws a custom rect
 * (Shift constrains straight lines horizontally/vertically or squares for shapes; Esc cancels).
 */

export interface DrawRectPx {
  x: number;
  y: number;
  w: number;
  h: number;
}

export function resolveDrawRect(
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  shift: boolean
): DrawRectPx {
  let dx = x2 - x1;
  let dy = y2 - y1;
  if (shift) {
    const side = Math.max(Math.abs(dx), Math.abs(dy));
    dx = dx < 0 ? -side : side;
    dy = dy < 0 ? -side : side;
  }
  return {
    x: Math.min(x1, x1 + dx),
    y: Math.min(y1, y1 + dy),
    w: Math.abs(dx),
    h: Math.abs(dy),
  };
}

interface ShapeDrawOverlayProps {
  shapeType: DocxShapeType | null;
  zoomPercent: number;
  contentPaddingLeftPx: number;
  contentPaddingTopPx: number;
  onCancel: () => void;
  onCommit: (
    shapeType: DocxShapeType,
    overrides: Partial<DocxShapeAttrs>
  ) => void;
}

export function ShapeDrawOverlay({
  shapeType,
  zoomPercent,
  contentPaddingLeftPx,
  contentPaddingTopPx,
  onCancel,
  onCommit,
}: ShapeDrawOverlayProps) {
  const overlayRef = useRef<HTMLDivElement>(null);
  const startRef = useRef<{ x: number; y: number } | null>(null);
  const [rect, setRect] = useState<DrawRectPx | null>(null);

  useEffect(() => {
    if (!shapeType) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "Escape") {
        startRef.current = null;
        setRect(null);
        onCancel();
      }
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [shapeType, onCancel]);

  if (!shapeType) return null;

  const zoom = Math.max(0.25, zoomPercent / 100);
  const isLine = shapeType === "line-short" || shapeType === "line-full";

  const localPt = (e: ReactPointerEvent<HTMLDivElement>) => {
    const box = overlayRef.current!.getBoundingClientRect();
    return {
      x: (e.clientX - box.left) / zoom,
      y: (e.clientY - box.top) / zoom,
    };
  };

  const handleDown = (e: ReactPointerEvent<HTMLDivElement>) => {
    if (e.button !== 0) return;
    e.preventDefault();
    e.stopPropagation();
    e.currentTarget.setPointerCapture(e.pointerId);
    const pt = localPt(e);
    startRef.current = pt;
    setRect({ x: pt.x, y: pt.y, w: 0, h: 0 });
  };

  const handleMove = (e: ReactPointerEvent<HTMLDivElement>) => {
    if (!startRef.current) return;
    const pt = localPt(e);
    if (isLine && e.shiftKey) {
      setRect({
        x: Math.min(startRef.current.x, pt.x),
        y: startRef.current.y - 8,
        w: Math.abs(pt.x - startRef.current.x),
        h: 16,
      });
      return;
    }
    setRect(
      resolveDrawRect(startRef.current.x, startRef.current.y, pt.x, pt.y, e.shiftKey)
    );
  };

  const handleUp = () => {
    const finalRect = rect;
    const start = startRef.current;
    startRef.current = null;
    setRect(null);
    if (!finalRect || !start) return;

    const defaults = DEFAULT_SHAPE_ATTRS[shapeType];
    const isClick = finalRect.w < 4 && finalRect.h < 4;
    const width = isClick
      ? defaults.width
      : Math.max(isLine ? 24 : 36, Math.round(finalRect.w));
    const height = isLine
      ? 16
      : isClick
        ? defaults.height
        : Math.max(24, Math.round(finalRect.h));

    // Estimate anchor position relative to the ProseMirror content area top-left
    const anchorX = Math.round(
      (isClick ? start.x : finalRect.x) - contentPaddingLeftPx
    );
    const sheetEl = overlayRef.current?.parentElement;
    const pmEl = sheetEl?.querySelector(".ProseMirror") as HTMLElement | null;
    const pmBottom =
      pmEl && overlayRef.current
        ? (pmEl.getBoundingClientRect().bottom -
            overlayRef.current.getBoundingClientRect().top) /
          zoom
        : contentPaddingTopPx;
    const targetY = isLine
      ? (isClick ? start.y : finalRect.y + finalRect.h / 2) - 8
      : isClick
        ? start.y
        : finalRect.y;

    onCommit(shapeType, {
      width,
      height,
      align: "left",
      wrapMode: "front",
      offsetX: Math.max(-600, Math.min(600, anchorX)),
      offsetY: Math.max(-1200, Math.min(1200, Math.round(targetY - pmBottom))),
    });
    onCancel();
  };

  return (
    <div
      ref={overlayRef}
      className="no-print absolute inset-0 z-30 cursor-crosshair select-none"
      style={{ touchAction: "none" }}
      onPointerDown={handleDown}
      onPointerMove={handleMove}
      onPointerUp={handleUp}
      onPointerCancel={() => {
        startRef.current = null;
        setRect(null);
        onCancel();
      }}
    >
      <div className="sticky top-2 mx-auto w-fit px-3 py-1 rounded-full bg-slate-900/90 text-white text-[11px] font-medium shadow-lg pointer-events-none">
        Kéo chuột trên trang để vẽ {isLine ? "đường kẻ" : "hình khối"} · Bấm{" "}
        <kbd className="px-1 rounded bg-white/20">Esc</kbd> để hủy
      </div>

      {rect && (
        <div
          style={{
            position: "absolute",
            left: rect.x,
            top: isLine ? rect.y + rect.h / 2 - 1 : rect.y,
            width: Math.max(2, rect.w),
            height: isLine ? 2 : Math.max(2, rect.h),
            border: isLine ? "none" : "1.5px dashed #2563EB",
            backgroundColor: isLine ? "#2563EB" : "rgba(37, 99, 235, 0.12)",
            pointerEvents: "none",
          }}
        />
      )}
    </div>
  );
}
