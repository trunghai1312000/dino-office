import { useEffect, useRef, useState } from "react";
import { NodeViewWrapper, type NodeViewProps } from "@tiptap/react";
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  GripVertical,
  RotateCcw,
  RotateCw,
  Trash2,
} from "lucide-react";

export type DocxShapeType =
  | "line-short"
  | "line-full"
  | "rect"
  | "rounded"
  | "circle"
  | "arrow"
  | "textbox";

export type DocxShapeWrapMode = "front" | "behind" | "block";
export type DocxShapeDash = "solid" | "dashed" | "dotted";

export interface DocxShapeAttrs {
  shapeType: DocxShapeType;
  width: number;
  height: number;
  fillColor: string;
  strokeColor: string;
  strokeWidth: number;
  strokeDash: DocxShapeDash;
  align: "left" | "center" | "right";
  label: string;
  offsetX: number;
  offsetY: number;
  rotation: number;
  wrapMode: DocxShapeWrapMode;
}

export const DEFAULT_SHAPE_ATTRS: Record<DocxShapeType, DocxShapeAttrs> = {
  "line-short": {
    shapeType: "line-short",
    width: 140,
    height: 16,
    fillColor: "transparent",
    strokeColor: "#0F172A",
    strokeWidth: 1.5,
    strokeDash: "solid",
    align: "center",
    label: "",
    offsetX: 0,
    offsetY: 0,
    rotation: 0,
    wrapMode: "front",
  },
  "line-full": {
    shapeType: "line-full",
    width: 560,
    height: 16,
    fillColor: "transparent",
    strokeColor: "#0F172A",
    strokeWidth: 1.5,
    strokeDash: "solid",
    align: "center",
    label: "",
    offsetX: 0,
    offsetY: 0,
    rotation: 0,
    wrapMode: "block",
  },
  rect: {
    shapeType: "rect",
    width: 240,
    height: 90,
    fillColor: "#EFF6FF",
    strokeColor: "#2563EB",
    strokeWidth: 1.5,
    strokeDash: "solid",
    align: "center",
    label: "Nội dung",
    offsetX: 0,
    offsetY: 0,
    rotation: 0,
    wrapMode: "front",
  },
  rounded: {
    shapeType: "rounded",
    width: 240,
    height: 90,
    fillColor: "#F0FDF4",
    strokeColor: "#16A34A",
    strokeWidth: 1.5,
    strokeDash: "solid",
    align: "center",
    label: "Ghi chú",
    offsetX: 0,
    offsetY: 0,
    rotation: 0,
    wrapMode: "front",
  },
  circle: {
    shapeType: "circle",
    width: 110,
    height: 110,
    fillColor: "#FEF3C7",
    strokeColor: "#D97706",
    strokeWidth: 1.5,
    strokeDash: "solid",
    align: "center",
    label: "Mục 1",
    offsetX: 0,
    offsetY: 0,
    rotation: 0,
    wrapMode: "front",
  },
  arrow: {
    shapeType: "arrow",
    width: 220,
    height: 44,
    fillColor: "#2563EB",
    strokeColor: "#1D4ED8",
    strokeWidth: 1,
    strokeDash: "solid",
    align: "center",
    label: "",
    offsetX: 0,
    offsetY: 0,
    rotation: 0,
    wrapMode: "front",
  },
  textbox: {
    shapeType: "textbox",
    width: 340,
    height: 84,
    fillColor: "#F8FAFC",
    strokeColor: "#94A3B8",
    strokeWidth: 1,
    strokeDash: "solid",
    align: "center",
    label: "Nội dung hộp văn bản...",
    offsetX: 0,
    offsetY: 0,
    rotation: 0,
    wrapMode: "front",
  },
};

const STROKE_SWATCHES = ["#0F172A", "#2563EB", "#DC2626", "#16A34A", "#D97706"];
const FILL_SWATCHES = [
  "transparent",
  "#EFF6FF",
  "#F0FDF4",
  "#FEF3C7",
  "#FEE2E2",
  "#F8FAFC",
];
const WIDTH_OPTIONS = [1, 1.5, 2, 3];

type DragMode =
  | "move-free"
  | "resize-right"
  | "resize-left"
  | "resize-top"
  | "resize-bottom"
  | "resize-corner"
  | "rotate";

interface DragState {
  mode: DragMode;
  startX: number;
  startY: number;
  zoom: number;
  origWidth: number;
  origHeight: number;
  origOffsetX: number;
  origOffsetY: number;
  centerX: number;
  centerY: number;
}

function getSheetZoom(el: HTMLElement | null): number {
  const sheet = el?.closest(".vn-docx-print-sheet") as HTMLElement | null;
  if (!sheet) return 1;
  const raw = parseFloat(sheet.style.zoom || "");
  if (Number.isFinite(raw) && raw > 0.1) return raw;
  return 1;
}

function dashArrayFor(dash: DocxShapeDash | undefined): string | undefined {
  if (dash === "dashed") return "6 4";
  if (dash === "dotted") return "2 3";
  return undefined;
}

function renderShapeSvg(attrs: DocxShapeAttrs, hideLabel: boolean) {
  const {
    shapeType,
    width,
    height,
    fillColor,
    strokeColor,
    strokeWidth,
    strokeDash,
    label,
  } = attrs;
  const sw = Math.max(0.5, Number(strokeWidth) || 1.5);
  const pad = Math.ceil(sw + 1);
  const fill = fillColor === "transparent" ? "none" : fillColor;
  const dashArray = dashArrayFor(strokeDash);
  const isLine = shapeType === "line-short" || shapeType === "line-full";

  return (
    <svg
      width={width}
      height={height}
      viewBox={`0 0 ${width} ${height}`}
      className="block max-w-full pointer-events-none"
      xmlns="http://www.w3.org/2000/svg"
    >
      {isLine && (
        <line
          x1={0}
          y1={height / 2}
          x2={width}
          y2={height / 2}
          stroke={strokeColor}
          strokeWidth={sw}
          strokeDasharray={dashArray}
          strokeLinecap="round"
        />
      )}

      {shapeType === "rect" && (
        <rect
          x={pad}
          y={pad}
          width={Math.max(4, width - pad * 2)}
          height={Math.max(4, height - pad * 2)}
          fill={fill}
          stroke={strokeColor}
          strokeWidth={sw}
          strokeDasharray={dashArray}
        />
      )}

      {shapeType === "rounded" && (
        <rect
          x={pad}
          y={pad}
          rx={12}
          ry={12}
          width={Math.max(4, width - pad * 2)}
          height={Math.max(4, height - pad * 2)}
          fill={fill}
          stroke={strokeColor}
          strokeWidth={sw}
          strokeDasharray={dashArray}
        />
      )}

      {shapeType === "textbox" && (
        <rect
          x={pad}
          y={pad}
          rx={4}
          ry={4}
          width={Math.max(4, width - pad * 2)}
          height={Math.max(4, height - pad * 2)}
          fill={fill}
          stroke={strokeColor}
          strokeWidth={sw}
          strokeDasharray={dashArray}
        />
      )}

      {shapeType === "circle" && (
        <ellipse
          cx={width / 2}
          cy={height / 2}
          rx={Math.max(4, width / 2 - pad)}
          ry={Math.max(4, height / 2 - pad)}
          fill={fill}
          stroke={strokeColor}
          strokeWidth={sw}
          strokeDasharray={dashArray}
        />
      )}

      {shapeType === "arrow" &&
        (() => {
          const headW = Math.min(28, width * 0.28);
          const midY = height / 2;
          const shaftHalf = Math.max(4, height * 0.19);
          const pts = [
            `2,${midY - shaftHalf}`,
            `${width - headW},${midY - shaftHalf}`,
            `${width - headW},3`,
            `${width - 3},${midY}`,
            `${width - headW},${height - 3}`,
            `${width - headW},${midY + shaftHalf}`,
            `2,${midY + shaftHalf}`,
          ].join(" ");
          return (
            <polygon
              points={pts}
              fill={fill}
              stroke={strokeColor}
              strokeWidth={sw}
              strokeDasharray={dashArray}
              strokeLinejoin="round"
            />
          );
        })()}

      {!isLine && !hideLabel && label && (
        <text
          x={shapeType === "arrow" ? width * 0.44 : width / 2}
          y={height / 2}
          textAnchor="middle"
          dominantBaseline="central"
          fill={
            shapeType === "arrow" && fillColor !== "transparent"
              ? "#FFFFFF"
              : "#0F172A"
          }
          fontSize="13"
          fontFamily='"Be Vietnam Pro", "Times New Roman", sans-serif'
          fontWeight={shapeType === "textbox" ? "400" : "600"}
        >
          {label}
        </text>
      )}
    </svg>
  );
}

export function ShapeNodeView({
  editor,
  getPos,
  node,
  selected,
  updateAttributes,
  deleteNode,
}: NodeViewProps) {
  const attrs = node.attrs as DocxShapeAttrs;
  const offsetX = Number(attrs.offsetX) || 0;
  const offsetY = Number(attrs.offsetY) || 0;
  const rotation = Number(attrs.rotation) || 0;
  const wrapMode: DocxShapeWrapMode =
    attrs.wrapMode === "behind" || attrs.wrapMode === "block"
      ? attrs.wrapMode
      : "front";
  const strokeDash: DocxShapeDash =
    attrs.strokeDash === "dashed" || attrs.strokeDash === "dotted"
      ? attrs.strokeDash
      : "solid";
  const isLine =
    attrs.shapeType === "line-short" || attrs.shapeType === "line-full";
  const isFloating = wrapMode !== "block";

  const [dragLabel, setDragLabel] = useState<string | null>(null);
  const [isEditingLabel, setIsEditingLabel] = useState(false);
  const dragRef = useRef<DragState | null>(null);
  const boxRef = useRef<HTMLDivElement | null>(null);
  const labelInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    if (isEditingLabel) {
      window.setTimeout(() => labelInputRef.current?.focus(), 0);
    }
  }, [isEditingLabel]);

  // Arrow-key precision nudge (1px, or 10px with Shift) + Delete shortcut
  useEffect(() => {
    if (!selected || isEditingLabel) return;
    const onKey = (e: KeyboardEvent) => {
      const target = e.target as HTMLElement | null;
      if (
        target &&
        (target.tagName === "INPUT" ||
          target.tagName === "TEXTAREA" ||
          target.tagName === "SELECT")
      ) {
        return;
      }
      const step = e.shiftKey ? 10 : 1;
      if (e.key === "ArrowLeft") {
        e.preventDefault();
        updateAttributes({
          offsetX: Math.max(-600, Math.min(600, offsetX - step)),
        });
      } else if (e.key === "ArrowRight") {
        e.preventDefault();
        updateAttributes({
          offsetX: Math.max(-600, Math.min(600, offsetX + step)),
        });
      } else if (e.key === "ArrowUp") {
        e.preventDefault();
        updateAttributes({
          offsetY: Math.max(-1200, Math.min(1200, offsetY - step)),
        });
      } else if (e.key === "ArrowDown") {
        e.preventDefault();
        updateAttributes({
          offsetY: Math.max(-1200, Math.min(1200, offsetY + step)),
        });
      } else if (e.key === "Delete" || e.key === "Backspace") {
        e.preventDefault();
        deleteNode();
      }
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [selected, isEditingLabel, offsetX, offsetY, updateAttributes, deleteNode]);

  useEffect(() => {
    const handleMove = (e: PointerEvent) => {
      const drag = dragRef.current;
      if (!drag) return;

      const rawDx = (e.clientX - drag.startX) / drag.zoom;
      const rawDy = (e.clientY - drag.startY) / drag.zoom;
      const dx = Math.round(rawDx);
      const dy = Math.round(rawDy);

      if (drag.mode === "move-free") {
        let effDx = dx;
        let effDy = dy;
        if (e.shiftKey) {
          if (Math.abs(dx) >= Math.abs(dy)) effDy = 0;
          else effDx = 0;
        }
        const nextX = Math.max(-600, Math.min(600, drag.origOffsetX + effDx));
        const nextY = Math.max(-1200, Math.min(1200, drag.origOffsetY + effDy));
        updateAttributes({ offsetX: nextX, offsetY: nextY });
        setDragLabel(
          `X: ${nextX >= 0 ? "+" : ""}${nextX}, Y: ${nextY >= 0 ? "+" : ""}${nextY} px`
        );
      } else if (drag.mode === "rotate") {
        const angleRad = Math.atan2(
          e.clientY - drag.centerY,
          e.clientX - drag.centerX
        );
        let deg = Math.round((angleRad * 180) / Math.PI) + 90;
        while (deg > 180) deg -= 360;
        while (deg <= -180) deg += 360;
        if (e.shiftKey) deg = Math.round(deg / 15) * 15;
        updateAttributes({ rotation: deg });
        setDragLabel(`Xoay: ${deg}°`);
      } else if (drag.mode === "resize-right") {
        const minW = isLine ? 24 : 36;
        const nextW = Math.max(minW, Math.min(680, drag.origWidth + dx));
        updateAttributes({ width: nextW });
        setDragLabel(
          isLine ? `Dài: ${nextW} px` : `${nextW} × ${drag.origHeight} px`
        );
      } else if (drag.mode === "resize-left") {
        const minW = isLine ? 24 : 36;
        const nextW = Math.max(minW, Math.min(680, drag.origWidth - dx));
        const deltaW = nextW - drag.origWidth;
        const shiftFactor =
          attrs.align === "left" ? -1 : attrs.align === "right" ? 0 : -0.5;
        const nextOffset = Math.max(
          -600,
          Math.min(600, drag.origOffsetX + Math.round(deltaW * shiftFactor))
        );
        updateAttributes({ width: nextW, offsetX: nextOffset });
        setDragLabel(
          isLine ? `Dài: ${nextW} px` : `${nextW} × ${drag.origHeight} px`
        );
      } else if (drag.mode === "resize-top") {
        const nextH = Math.max(24, Math.min(480, drag.origHeight - dy));
        const deltaH = nextH - drag.origHeight;
        const nextOffsetY = Math.max(
          -1200,
          Math.min(1200, drag.origOffsetY - Math.round(deltaH / 2))
        );
        updateAttributes({ height: nextH, offsetY: nextOffsetY });
        setDragLabel(`${drag.origWidth} × ${nextH} px`);
      } else if (drag.mode === "resize-bottom") {
        const nextH = Math.max(24, Math.min(480, drag.origHeight + dy));
        updateAttributes({ height: nextH });
        setDragLabel(`${drag.origWidth} × ${nextH} px`);
      } else if (drag.mode === "resize-corner") {
        let nextW = Math.max(36, Math.min(680, drag.origWidth + dx));
        let nextH = Math.max(24, Math.min(480, drag.origHeight + dy));
        if (e.shiftKey && drag.origWidth > 0 && drag.origHeight > 0) {
          const ratio = drag.origHeight / drag.origWidth;
          nextH = Math.max(24, Math.min(480, Math.round(nextW * ratio)));
        }
        updateAttributes({ width: nextW, height: nextH });
        setDragLabel(`${nextW} × ${nextH} px`);
      }
    };

    const handleUp = () => {
      if (dragRef.current) {
        dragRef.current = null;
        setDragLabel(null);
      }
    };

    window.addEventListener("pointermove", handleMove);
    window.addEventListener("pointerup", handleUp);
    return () => {
      window.removeEventListener("pointermove", handleMove);
      window.removeEventListener("pointerup", handleUp);
    };
  }, [isLine, updateAttributes]);

  const startDrag = (mode: DragMode, e: React.PointerEvent) => {
    e.stopPropagation();
    e.preventDefault();
    const pos = typeof getPos === "function" ? getPos() : undefined;
    if (typeof pos === "number" && !selected) {
      try {
        editor.commands.setNodeSelection(pos);
      } catch {
        // Ignore if selection cannot be set during unmount
      }
    }
    const rect = boxRef.current?.getBoundingClientRect();
    dragRef.current = {
      mode,
      startX: e.clientX,
      startY: e.clientY,
      zoom: getSheetZoom(boxRef.current),
      origWidth: Number(attrs.width) || 140,
      origHeight: Number(attrs.height) || 16,
      origOffsetX: offsetX,
      origOffsetY: offsetY,
      centerX: rect ? rect.left + rect.width / 2 : e.clientX,
      centerY: rect ? rect.top + rect.height / 2 : e.clientY,
    };
  };

  const alignClass =
    attrs.align === "left"
      ? "justify-start"
      : attrs.align === "right"
        ? "justify-end"
        : "justify-center";

  const hasTransformChanges = offsetX !== 0 || offsetY !== 0 || rotation !== 0;

  return (
    <NodeViewWrapper
      as="div"
      className={`relative flex ${alignClass} group select-none ${
        isFloating
          ? "h-0 overflow-visible my-0 pointer-events-none"
          : isLine
            ? "my-0.5"
            : "my-2"
      }`}
      contentEditable={false}
    >
      <div
        ref={boxRef}
        style={{
          transform: `translate(${offsetX}px, ${offsetY}px)`,
          zIndex: selected ? 25 : wrapMode === "behind" ? 1 : 15,
        }}
        className="relative inline-flex items-center justify-center pointer-events-auto"
      >
        {/* Rotatable SVG + resize/rotate handles */}
        <div
          style={{
            transform: rotation !== 0 ? `rotate(${rotation}deg)` : undefined,
            minHeight: isLine ? "16px" : undefined,
          }}
          onPointerDown={(e) => {
            if (!isEditingLabel) startDrag("move-free", e);
          }}
          onDoubleClick={(e) => {
            if (!isLine) {
              e.stopPropagation();
              setIsEditingLabel(true);
            }
          }}
          className={`relative inline-flex items-center justify-center rounded-sm cursor-move transition-shadow ${
            selected
              ? "ring-2 ring-workspace-primary/70 ring-offset-2"
              : "hover:ring-1 hover:ring-blue-300"
          }`}
          title={
            isLine
              ? "Kéo tự do 4 hướng (Shift khóa trục) · Kéo 2 đầu tròn đổi độ dài · Nút tròn trên để xoay"
              : "Kéo tự do 4 hướng · Nháy đúp để sửa chữ · Kéo cạnh/góc đổi kích thước · ↑↓←→ nhích 1px"
          }
        >
          {renderShapeSvg(attrs, isEditingLabel)}

          {/* Inline label editor on double-click */}
          {isEditingLabel && !isLine && (
            <input
              ref={labelInputRef}
              type="text"
              value={attrs.label}
              onChange={(e) => updateAttributes({ label: e.target.value })}
              onBlur={() => setIsEditingLabel(false)}
              onKeyDown={(e) => {
                if (e.key === "Enter" || e.key === "Escape") {
                  setIsEditingLabel(false);
                }
              }}
              onPointerDown={(e) => e.stopPropagation()}
              className="absolute inset-x-2 top-1/2 -translate-y-1/2 h-7 px-2 rounded border border-workspace-primary bg-white/95 text-center text-xs font-medium text-workspace-ink focus:outline-none shadow-sm"
            />
          )}

          {/* Rotate handle */}
          {selected && (
            <div className="no-print absolute -top-6 left-1/2 -translate-x-1/2 flex flex-col items-center">
              <button
                type="button"
                aria-label="Kéo để xoay hình"
                title="Kéo để xoay (giữ Shift làm tròn 15°)"
                onPointerDown={(e) => startDrag("rotate", e)}
                className="w-4 h-4 rounded-full bg-white border border-workspace-primary text-workspace-primary shadow flex items-center justify-center cursor-grab active:cursor-grabbing"
              >
                <RotateCw className="w-2.5 h-2.5" />
              </button>
              <span className="w-px h-2 bg-workspace-primary/60" />
            </div>
          )}

          {/* Direct resize handles for lines (visible on hover AND when selected) */}
          {isLine && (
            <>
              <button
                type="button"
                aria-label="Kéo đầu trái để đổi độ dài"
                title="Kéo để đổi độ dài"
                onPointerDown={(e) => startDrag("resize-left", e)}
                className={`no-print absolute -left-2.5 top-1/2 -translate-y-1/2 w-4 h-4 rounded-full bg-white border-2 border-workspace-primary shadow cursor-ew-resize z-30 transition-opacity ${
                  selected ? "opacity-100" : "opacity-0 group-hover:opacity-100"
                }`}
              />
              <button
                type="button"
                aria-label="Kéo đầu phải để đổi độ dài"
                title="Kéo để đổi độ dài"
                onPointerDown={(e) => startDrag("resize-right", e)}
                className={`no-print absolute -right-2.5 top-1/2 -translate-y-1/2 w-4 h-4 rounded-full bg-white border-2 border-workspace-primary shadow cursor-ew-resize z-30 transition-opacity ${
                  selected ? "opacity-100" : "opacity-0 group-hover:opacity-100"
                }`}
              />
            </>
          )}

          {selected && !isLine && (
            <>
              <button
                type="button"
                aria-label="Kéo cạnh trái để đổi chiều rộng"
                onPointerDown={(e) => startDrag("resize-left", e)}
                className="no-print absolute -left-1.5 top-1/2 -translate-y-1/2 w-2.5 h-6 rounded-full bg-white border-2 border-workspace-primary shadow cursor-ew-resize"
              />
              <button
                type="button"
                aria-label="Kéo cạnh phải để đổi chiều rộng"
                onPointerDown={(e) => startDrag("resize-right", e)}
                className="no-print absolute -right-1.5 top-1/2 -translate-y-1/2 w-2.5 h-6 rounded-full bg-white border-2 border-workspace-primary shadow cursor-ew-resize"
              />
              <button
                type="button"
                aria-label="Kéo cạnh trên để đổi chiều cao"
                onPointerDown={(e) => startDrag("resize-top", e)}
                className="no-print absolute left-1/2 -translate-x-1/2 -top-1.5 h-2.5 w-6 rounded-full bg-white border-2 border-workspace-primary shadow cursor-ns-resize"
              />
              <button
                type="button"
                aria-label="Kéo cạnh dưới để đổi chiều cao"
                onPointerDown={(e) => startDrag("resize-bottom", e)}
                className="no-print absolute left-1/2 -translate-x-1/2 -bottom-1.5 h-2.5 w-6 rounded-full bg-white border-2 border-workspace-primary shadow cursor-ns-resize"
              />
              <button
                type="button"
                aria-label="Kéo góc để đổi rộng và cao"
                onPointerDown={(e) => startDrag("resize-corner", e)}
                className="no-print absolute -right-2 -bottom-2 w-3.5 h-3.5 rounded-full bg-workspace-primary border-2 border-white shadow cursor-nwse-resize"
              />
            </>
          )}
        </div>

        {/* Live drag tooltip */}
        {dragLabel && (
          <span className="no-print absolute -bottom-7 left-1/2 -translate-x-1/2 px-2 py-0.5 rounded bg-slate-900 text-white text-[10px] font-medium tabular-nums whitespace-nowrap pointer-events-none z-40">
            {dragLabel}
          </span>
        )}

        {/* Anchor drag handle (moves anchor between paragraphs) */}
        {!isFloating && (
          <div
            data-drag-handle=""
            onPointerDown={(e) => e.stopPropagation()}
            title="Kéo để đổi vị trí đoạn neo"
            className={`no-print absolute -left-6 top-1/2 -translate-y-1/2 w-5 h-6 rounded flex items-center justify-center bg-white border border-workspace-border shadow-sm text-slate-400 hover:text-workspace-primary cursor-move transition-opacity ${
              selected ? "opacity-100" : "opacity-0 group-hover:opacity-100"
            }`}
          >
            <GripVertical className="w-3.5 h-3.5" />
          </div>
        )}

        {/* Compact horizontal inspector bar above selected shape */}
        {selected && (
          <div
            className="no-print absolute -top-[62px] left-1/2 -translate-x-1/2 z-40 flex items-center gap-1.5 bg-white border border-workspace-border rounded-lg shadow-xl px-2 py-1 text-[11px] whitespace-nowrap"
            onClick={(e) => e.stopPropagation()}
            onPointerDown={(e) => e.stopPropagation()}
          >
            {/* Wrap mode */}
            <div className="flex items-center gap-0.5" title="Chế độ vị trí">
              {(
                [
                  ["front", "Trên chữ"],
                  ["behind", "Dưới chữ"],
                  ["block", "Chiếm dòng"],
                ] as const
              ).map(([val, lbl]) => (
                <button
                  key={val}
                  type="button"
                  onClick={() => updateAttributes({ wrapMode: val })}
                  className={`px-1.5 h-6 rounded text-[10px] font-medium ${
                    wrapMode === val
                      ? "bg-blue-50 text-workspace-primary ring-1 ring-blue-200"
                      : "text-workspace-muted hover:bg-slate-100"
                  }`}
                >
                  {lbl}
                </button>
              ))}
            </div>

            <span className="h-4 w-px bg-slate-200" />

            {!isLine && (
              <>
                <input
                  type="text"
                  value={attrs.label}
                  onChange={(e) => updateAttributes({ label: e.target.value })}
                  placeholder="Nhãn..."
                  className="w-20 h-6 px-1.5 rounded border border-workspace-border text-[11px] text-workspace-ink focus:outline-none focus:ring-1 focus:ring-workspace-primary"
                />
                <span className="h-4 w-px bg-slate-200" />
              </>
            )}

            {/* Alignment */}
            <div className="flex items-center gap-0.5">
              {(
                [
                  ["left", AlignLeft, "Căn trái"],
                  ["center", AlignCenter, "Căn giữa"],
                  ["right", AlignRight, "Căn phải"],
                ] as const
              ).map(([val, Icon, title]) => (
                <button
                  key={val}
                  type="button"
                  onClick={() => updateAttributes({ align: val, offsetX: 0 })}
                  title={title}
                  className={`w-6 h-6 rounded flex items-center justify-center ${
                    attrs.align === val
                      ? "bg-blue-50 text-workspace-primary"
                      : "text-workspace-muted hover:bg-slate-100"
                  }`}
                >
                  <Icon className="w-3 h-3" />
                </button>
              ))}
            </div>

            {hasTransformChanges && (
              <button
                type="button"
                onClick={() =>
                  updateAttributes({ offsetX: 0, offsetY: 0, rotation: 0 })
                }
                title="Đặt lại vị trí & góc xoay"
                className="w-6 h-6 rounded flex items-center justify-center text-workspace-muted hover:bg-slate-100"
              >
                <RotateCcw className="w-3 h-3" />
              </button>
            )}

            <span className="h-4 w-px bg-slate-200" />

            {/* Stroke width & dash */}
            <select
              value={String(Number(attrs.strokeWidth) || 1.5)}
              onChange={(e) =>
                updateAttributes({ strokeWidth: Number(e.target.value) })
              }
              title="Độ dày nét"
              className="h-6 px-1 rounded border border-workspace-border bg-white text-[10px]"
            >
              {WIDTH_OPTIONS.map((w) => (
                <option key={w} value={String(w)}>
                  {w}px
                </option>
              ))}
            </select>
            <select
              value={strokeDash}
              onChange={(e) =>
                updateAttributes({ strokeDash: e.target.value as DocxShapeDash })
              }
              title="Kiểu nét"
              className="h-6 px-1 rounded border border-workspace-border bg-white text-[10px]"
            >
              <option value="solid">Liền</option>
              <option value="dashed">Đứt</option>
              <option value="dotted">Chấm</option>
            </select>

            <span className="h-4 w-px bg-slate-200" />

            {/* Stroke swatches */}
            <div className="flex items-center gap-0.5" title="Màu viền / nét">
              {STROKE_SWATCHES.map((hex) => (
                <button
                  key={hex}
                  type="button"
                  onClick={() => updateAttributes({ strokeColor: hex })}
                  className={`w-4 h-4 rounded-full border ${
                    attrs.strokeColor === hex
                      ? "border-workspace-ink scale-110"
                      : "border-slate-300"
                  }`}
                  style={{ backgroundColor: hex }}
                />
              ))}
            </div>

            {!isLine && (
              <>
                <span className="h-4 w-px bg-slate-200" />
                <div className="flex items-center gap-0.5" title="Màu nền">
                  {FILL_SWATCHES.map((hex) => (
                    <button
                      key={hex}
                      type="button"
                      onClick={() => updateAttributes({ fillColor: hex })}
                      title={hex === "transparent" ? "Không nền" : hex}
                      className={`w-4 h-4 rounded border ${
                        attrs.fillColor === hex
                          ? "border-workspace-primary scale-110"
                          : "border-slate-300"
                      }`}
                      style={{
                        backgroundColor: hex === "transparent" ? "#FFFFFF" : hex,
                        backgroundImage:
                          hex === "transparent"
                            ? "linear-gradient(135deg, transparent 45%, #ef4444 45%, #ef4444 55%, transparent 55%)"
                            : undefined,
                      }}
                    />
                  ))}
                </div>
              </>
            )}

            <span className="h-4 w-px bg-slate-200" />

            <button
              type="button"
              onClick={() => deleteNode()}
              title="Xóa hình khối"
              aria-label="Xóa hình khối"
              className="w-6 h-6 rounded flex items-center justify-center text-slate-400 hover:text-status-danger hover:bg-red-50"
            >
              <Trash2 className="w-3.5 h-3.5" />
            </button>
          </div>
        )}
      </div>
    </NodeViewWrapper>
  );
}
