import { useRef, useState, type PointerEvent as ReactPointerEvent } from "react";
import {
  nextInkId,
  simplifyStrokePoints,
  strokeHitTest,
  strokePathD,
  type InkPoint,
  type InkStroke,
  type InkTool,
} from "@/modules/docx/features/inkEngine";

interface InkOverlayProps {
  tool: InkTool;
  color: string;
  width: number;
  zoomPercent: number;
  strokes: InkStroke[];
  onAddStroke: (stroke: InkStroke) => void;
  onRemoveStrokes: (ids: string[]) => void;
}

export function InkOverlay({
  tool,
  color,
  width,
  zoomPercent,
  strokes,
  onAddStroke,
  onRemoveStrokes,
}: InkOverlayProps) {
  const svgRef = useRef<SVGSVGElement>(null);
  const drawingRef = useRef<InkPoint[] | null>(null);
  const erasingRef = useRef<Set<string> | null>(null);
  const [livePoints, setLivePoints] = useState<InkPoint[] | null>(null);

  const zoomFactor = Math.max(0.25, zoomPercent / 100);
  const isDrawing = tool === "pen" || tool === "highlighter";
  const isErasing = tool === "eraser";
  const active = isDrawing || isErasing;

  if (!active && strokes.length === 0) return null;

  const localPoint = (e: ReactPointerEvent<SVGSVGElement>): InkPoint => {
    const rect = svgRef.current!.getBoundingClientRect();
    return {
      x: (e.clientX - rect.left) / zoomFactor,
      y: (e.clientY - rect.top) / zoomFactor,
    };
  };

  const eraseAt = (pt: InkPoint) => {
    const hitIds: string[] = [];
    for (const s of strokes) {
      if (erasingRef.current?.has(s.id)) continue;
      if (strokeHitTest(s, pt, 8)) {
        erasingRef.current?.add(s.id);
        hitIds.push(s.id);
      }
    }
    if (hitIds.length > 0) onRemoveStrokes(hitIds);
  };

  const handlePointerDown = (e: ReactPointerEvent<SVGSVGElement>) => {
    if (!active || e.button !== 0) return;
    e.preventDefault();
    e.currentTarget.setPointerCapture(e.pointerId);
    const pt = localPoint(e);
    if (isDrawing) {
      drawingRef.current = [pt];
      setLivePoints([pt]);
    } else if (isErasing) {
      erasingRef.current = new Set();
      eraseAt(pt);
    }
  };

  const handlePointerMove = (e: ReactPointerEvent<SVGSVGElement>) => {
    if (isDrawing && drawingRef.current) {
      const pt = localPoint(e);
      drawingRef.current.push(pt);
      setLivePoints([...drawingRef.current]);
    } else if (isErasing && erasingRef.current) {
      eraseAt(localPoint(e));
    }
  };

  const handlePointerUp = () => {
    if (isDrawing && drawingRef.current) {
      const simplified = simplifyStrokePoints(drawingRef.current, 1.5);
      drawingRef.current = null;
      setLivePoints(null);
      if (simplified.length > 0) {
        onAddStroke({
          id: nextInkId(),
          kind: tool === "highlighter" ? "highlighter" : "pen",
          color,
          width: tool === "highlighter" ? Math.max(10, width * 2.5) : width,
          points: simplified,
        });
      }
    }
    erasingRef.current = null;
  };

  const liveWidth = tool === "highlighter" ? Math.max(10, width * 2.5) : width;

  return (
    <svg
      ref={svgRef}
      className="vn-docx-ink-overlay w-full h-full"
      style={{
        pointerEvents: active ? "auto" : "none",
        touchAction: active ? "none" : undefined,
        cursor: isErasing ? "cell" : isDrawing ? "crosshair" : "default",
      }}
      onPointerDown={handlePointerDown}
      onPointerMove={handlePointerMove}
      onPointerUp={handlePointerUp}
      onPointerCancel={handlePointerUp}
    >
      {strokes.map((s) => (
        <path
          key={s.id}
          d={strokePathD(s.points)}
          fill="none"
          stroke={s.color}
          strokeWidth={s.width}
          strokeLinecap="round"
          strokeLinejoin="round"
          strokeOpacity={s.kind === "highlighter" ? 0.35 : 1}
          style={
            s.kind === "highlighter"
              ? { mixBlendMode: "multiply" }
              : undefined
          }
        />
      ))}
      {livePoints && livePoints.length > 0 && (
        <path
          d={strokePathD(livePoints)}
          fill="none"
          stroke={color}
          strokeWidth={liveWidth}
          strokeLinecap="round"
          strokeLinejoin="round"
          strokeOpacity={tool === "highlighter" ? 0.35 : 1}
          style={
            tool === "highlighter" ? { mixBlendMode: "multiply" } : undefined
          }
        />
      )}
    </svg>
  );
}
