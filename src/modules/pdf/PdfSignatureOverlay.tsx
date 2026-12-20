import { useEffect, useRef, useState } from "react";
import { Check, ImagePlus, Move, X } from "lucide-react";
import { Button } from "@/components/ui/Button";

export interface SignatureDraft {
  name: string;
  bytes: Uint8Array;
  mimeType: "image/png" | "image/jpeg";
  objectUrl: string;
  naturalWidth: number;
  naturalHeight: number;
}

export interface SignaturePlacement {
  xPct: number;
  yPct: number;
  widthPct: number;
  heightPct: number;
}

interface PdfSignatureOverlayProps {
  signature: SignatureDraft;
  pageNumber: number;
  containerWidth: number;
  containerHeight: number;
  isApplying: boolean;
  onApply: (placement: SignaturePlacement) => void;
  onChangeImage: () => void;
  onCancel: () => void;
}

type DragState =
  | {
      mode: "move";
      startX: number;
      startY: number;
      originXPct: number;
      originYPct: number;
    }
  | {
      mode: "resize";
      startX: number;
      startY: number;
      originWidthPct: number;
    };

export function PdfSignatureOverlay({
  signature,
  pageNumber,
  containerWidth,
  containerHeight,
  isApplying,
  onApply,
  onChangeImage,
  onCancel,
}: PdfSignatureOverlayProps) {
  const aspectRatio =
    signature.naturalWidth > 0 && signature.naturalHeight > 0
      ? signature.naturalWidth / signature.naturalHeight
      : 2.5;

  const computeHeightPct = (widthPct: number): number => {
    if (containerWidth <= 0 || containerHeight <= 0) return widthPct * 0.4;
    const pixelW = widthPct * containerWidth;
    const pixelH = pixelW / aspectRatio;
    return Math.max(0.03, Math.min(0.8, pixelH / containerHeight));
  };

  const [placement, setPlacement] = useState<SignaturePlacement>(() => {
    const initialW = 0.28;
    const initialH = computeHeightPct(initialW);
    return {
      xPct: 0.62,
      yPct: Math.max(0.05, Math.min(0.75, 0.72 - initialH / 2)),
      widthPct: initialW,
      heightPct: initialH,
    };
  });

  const dragRef = useRef<DragState | null>(null);

  // Recompute heightPct whenever signature image or canvas dimensions change
  useEffect(() => {
    setPlacement((prev) => {
      const h = computeHeightPct(prev.widthPct);
      const x = Math.max(0, Math.min(1 - prev.widthPct, prev.xPct));
      const y = Math.max(0, Math.min(1 - h, prev.yPct));
      return { ...prev, xPct: x, yPct: y, heightPct: h };
    });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [signature.objectUrl, containerWidth, containerHeight]);

  useEffect(() => {
    const handlePointerMove = (e: PointerEvent) => {
      const drag = dragRef.current;
      if (!drag || containerWidth <= 0 || containerHeight <= 0) return;

      const dxPct = (e.clientX - drag.startX) / containerWidth;
      const dyPct = (e.clientY - drag.startY) / containerHeight;

      if (drag.mode === "move") {
        setPlacement((prev) => ({
          ...prev,
          xPct: Math.max(0, Math.min(1 - prev.widthPct, drag.originXPct + dxPct)),
          yPct: Math.max(0, Math.min(1 - prev.heightPct, drag.originYPct + dyPct)),
        }));
      } else {
        setPlacement((prev) => {
          const maxW = Math.min(0.85, 1 - prev.xPct);
          const nextW = Math.max(0.06, Math.min(maxW, drag.originWidthPct + dxPct));
          let nextH = computeHeightPct(nextW);
          if (prev.yPct + nextH > 1) {
            nextH = 1 - prev.yPct;
            const clampedW = Math.max(
              0.06,
              (nextH * containerHeight * aspectRatio) / containerWidth
            );
            return { ...prev, widthPct: clampedW, heightPct: nextH };
          }
          return { ...prev, widthPct: nextW, heightPct: nextH };
        });
      }
    };

    const handlePointerUp = () => {
      dragRef.current = null;
    };

    window.addEventListener("pointermove", handlePointerMove);
    window.addEventListener("pointerup", handlePointerUp);
    return () => {
      window.removeEventListener("pointermove", handlePointerMove);
      window.removeEventListener("pointerup", handlePointerUp);
    };
  });

  const leftPx = placement.xPct * containerWidth;
  const topPx = placement.yPct * containerHeight;
  const widthPx = placement.widthPct * containerWidth;
  const heightPx = placement.heightPct * containerHeight;

  return (
    <div className="absolute inset-0 z-20 select-none">
      {/* Subtle tint indicating active signature placement mode */}
      <div className="absolute inset-0 bg-blue-500/[0.03] pointer-events-none" />

      {/* Draggable / resizable signature box */}
      <div
        style={{
          left: `${leftPx}px`,
          top: `${topPx}px`,
          width: `${widthPx}px`,
          height: `${heightPx}px`,
        }}
        onPointerDown={(e) => {
          e.stopPropagation();
          dragRef.current = {
            mode: "move",
            startX: e.clientX,
            startY: e.clientY,
            originXPct: placement.xPct,
            originYPct: placement.yPct,
          };
        }}
        className="absolute cursor-move border-2 border-dashed border-workspace-primary bg-white/40 rounded-sm shadow-sm group"
      >
        <img
          src={signature.objectUrl}
          alt={signature.name}
          draggable={false}
          className="w-full h-full object-contain pointer-events-none"
        />

        <span className="absolute -top-6 left-0 inline-flex items-center gap-1 px-1.5 py-0.5 rounded bg-workspace-primary text-white text-[10px] font-medium whitespace-nowrap pointer-events-none">
          <Move className="w-2.5 h-2.5" />
          Kéo để đặt vị trí
        </span>

        {/* Bottom-right resize handle */}
        <button
          type="button"
          aria-label="Kéo để đổi kích thước chữ ký"
          onPointerDown={(e) => {
            e.stopPropagation();
            dragRef.current = {
              mode: "resize",
              startX: e.clientX,
              startY: e.clientY,
              originWidthPct: placement.widthPct,
            };
          }}
          className="absolute -right-2 -bottom-2 w-4 h-4 rounded-full bg-workspace-primary border-2 border-white shadow cursor-nwse-resize"
        />
      </div>

      {/* Floating action bar at bottom center of page */}
      <div
        className="no-print absolute bottom-3 left-1/2 -translate-x-1/2 flex items-center gap-2 bg-white border border-workspace-border rounded-xl shadow-lg px-3 py-2"
        onClick={(e) => e.stopPropagation()}
      >
        <Button
          variant="primary"
          size="sm"
          disabled={isApplying}
          icon={<Check className="w-3.5 h-3.5" />}
          onClick={() => onApply(placement)}
        >
          {isApplying ? "Đang chèn..." : `Áp dụng lên trang ${pageNumber}`}
        </Button>
        <Button
          variant="secondary"
          size="sm"
          disabled={isApplying}
          icon={<ImagePlus className="w-3.5 h-3.5" />}
          onClick={onChangeImage}
        >
          Đổi ảnh
        </Button>
        <Button
          variant="ghost"
          size="sm"
          disabled={isApplying}
          icon={<X className="w-3.5 h-3.5" />}
          onClick={onCancel}
        >
          Hủy
        </Button>
      </div>
    </div>
  );
}
