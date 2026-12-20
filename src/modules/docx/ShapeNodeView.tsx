import { useEffect, useRef, useState } from "react";
import { NodeViewWrapper, type NodeViewProps } from "@tiptap/react";
import {
  AlignCenter,
  AlignLeft,
  AlignRight,
  GripVertical,
  RotateCcw,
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

export interface DocxShapeAttrs {
  shapeType: DocxShapeType;
  width: number;
  height: number;
  fillColor: string;
  strokeColor: string;
  strokeWidth: number;
  align: "left" | "center" | "right";
  label: string;
  offsetX: number;
}

export const DEFAULT_SHAPE_ATTRS: Record<DocxShapeType, DocxShapeAttrs> = {
  "line-short": {
    shapeType: "line-short",
    width: 140,
    height: 14,
    fillColor: "transparent",
    strokeColor: "#0F172A",
    strokeWidth: 1.5,
    align: "center",
    label: "",
    offsetX: 0,
  },
  "line-full": {
    shapeType: "line-full",
    width: 560,
    height: 14,
    fillColor: "transparent",
    strokeColor: "#0F172A",
    strokeWidth: 1.5,
    align: "center",
    label: "",
    offsetX: 0,
  },
  rect: {
    shapeType: "rect",
    width: 240,
    height: 90,
    fillColor: "#EFF6FF",
    strokeColor: "#2563EB",
    strokeWidth: 1.5,
    align: "center",
    label: "Nội dung",
    offsetX: 0,
  },
  rounded: {
    shapeType: "rounded",
    width: 240,
    height: 90,
    fillColor: "#F0FDF4",
    strokeColor: "#16A34A",
    strokeWidth: 1.5,
    align: "center",
    label: "Ghi chú",
    offsetX: 0,
  },
  circle: {
    shapeType: "circle",
    width: 110,
    height: 110,
    fillColor: "#FEF3C7",
    strokeColor: "#D97706",
    strokeWidth: 1.5,
    align: "center",
    label: "Mục 1",
    offsetX: 0,
  },
  arrow: {
    shapeType: "arrow",
    width: 220,
    height: 44,
    fillColor: "#2563EB",
    strokeColor: "#1D4ED8",
    strokeWidth: 1,
    align: "center",
    label: "",
    offsetX: 0,
  },
  textbox: {
    shapeType: "textbox",
    width: 420,
    height: 84,
    fillColor: "#F8FAFC",
    strokeColor: "#94A3B8",
    strokeWidth: 1,
    align: "center",
    label: "Nội dung hộp văn bản...",
    offsetX: 0,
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

type DragMode =
  | "move-x"
  | "resize-right"
  | "resize-left"
  | "resize-bottom"
  | "resize-corner";

interface DragState {
  mode: DragMode;
  startX: number;
  startY: number;
  origWidth: number;
  origHeight: number;
  origOffsetX: number;
}

function renderShapeSvg(attrs: DocxShapeAttrs, hideLabel: boolean) {
  const { shapeType, width, height, fillColor, strokeColor, strokeWidth, label } =
    attrs;
  const sw = Math.max(0.5, Number(strokeWidth) || 1.5);
  const pad = Math.ceil(sw + 1);
  const fill = fillColor === "transparent" ? "none" : fillColor;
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
        />
      )}

      {shapeType === "arrow" && (() => {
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
  node,
  selected,
  updateAttributes,
  deleteNode,
}: NodeViewProps) {
  const attrs = node.attrs as DocxShapeAttrs;
  const offsetX = Number(attrs.offsetX) || 0;
  const isLine =
    attrs.shapeType === "line-short" || attrs.shapeType === "line-full";

  const [dragLabel, setDragLabel] = useState<string | null>(null);
  const [isEditingLabel, setIsEditingLabel] = useState(false);
  const dragRef = useRef<DragState | null>(null);
  const labelInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    if (isEditingLabel) {
      window.setTimeout(() => labelInputRef.current?.focus(), 0);
    }
  }, [isEditingLabel]);

  useEffect(() => {
    const handleMove = (e: PointerEvent) => {
      const drag = dragRef.current;
      if (!drag) return;

      const dx = Math.round(e.clientX - drag.startX);
      const dy = Math.round(e.clientY - drag.startY);

      if (drag.mode === "move-x") {
        const nextOffset = Math.max(-240, Math.min(240, drag.origOffsetX + dx));
        updateAttributes({ offsetX: nextOffset });
        setDragLabel(
          `Dịch ngang: ${nextOffset >= 0 ? "+" : ""}${nextOffset} px`
        );
      } else if (drag.mode === "resize-right") {
        const minW = isLine ? 30 : 40;
        const nextW = Math.max(minW, Math.min(660, drag.origWidth + dx));
        updateAttributes({ width: nextW });
        setDragLabel(
          isLine ? `Dài: ${nextW} px` : `${nextW} × ${drag.origHeight} px`
        );
      } else if (drag.mode === "resize-left") {
        const minW = isLine ? 30 : 40;
        const nextW = Math.max(minW, Math.min(660, drag.origWidth - dx));
        const deltaW = nextW - drag.origWidth;
        const nextOffset = Math.max(
          -240,
          Math.min(240, drag.origOffsetX - Math.round(deltaW / 2))
        );
        updateAttributes({ width: nextW, offsetX: nextOffset });
        setDragLabel(`Dài: ${nextW} px`);
      } else if (drag.mode === "resize-bottom") {
        const nextH = Math.max(28, Math.min(360, drag.origHeight + dy));
        updateAttributes({ height: nextH });
        setDragLabel(`${drag.origWidth} × ${nextH} px`);
      } else if (drag.mode === "resize-corner") {
        const nextW = Math.max(40, Math.min(660, drag.origWidth + dx));
        const nextH = Math.max(28, Math.min(360, drag.origHeight + dy));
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
    dragRef.current = {
      mode,
      startX: e.clientX,
      startY: e.clientY,
      origWidth: Number(attrs.width) || 140,
      origHeight: Number(attrs.height) || 40,
      origOffsetX: offsetX,
    };
  };

  const alignClass =
    attrs.align === "left"
      ? "justify-start"
      : attrs.align === "right"
        ? "justify-end"
        : "justify-center";

  return (
    <NodeViewWrapper
      as="div"
      className={`relative my-2 flex ${alignClass} group select-none`}
      contentEditable={false}
    >
      <div
        style={{
          transform: offsetX !== 0 ? `translateX(${offsetX}px)` : undefined,
        }}
        onPointerDown={(e) => {
          if (!isEditingLabel) startDrag("move-x", e);
        }}
        onDoubleClick={(e) => {
          if (!isLine) {
            e.stopPropagation();
            setIsEditingLabel(true);
          }
        }}
        className={`relative inline-flex items-center justify-center rounded-sm cursor-grab active:cursor-grabbing transition-shadow ${
          selected
            ? "ring-2 ring-workspace-primary/70 ring-offset-2"
            : "hover:ring-1 hover:ring-blue-300"
        }`}
        title={
          isLine
            ? "Kéo thân để dịch trái/phải · Kéo 2 đầu tròn để dài/ngắn"
            : "Kéo thân để dịch ngang · Nháy đúp để sửa chữ · Kéo góc/cạnh để đổi kích thước"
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

        {/* Live drag tooltip */}
        {dragLabel && (
          <span className="no-print absolute -bottom-7 left-1/2 -translate-x-1/2 px-2 py-0.5 rounded bg-slate-900 text-white text-[10px] font-medium tabular-nums whitespace-nowrap pointer-events-none z-40">
            {dragLabel}
          </span>
        )}

        {/* Vertical block drag-handle (moves shape up/down between paragraphs) */}
        <div
          data-drag-handle=""
          onPointerDown={(e) => e.stopPropagation()}
          title="Kéo để di chuyển hình lên / xuống giữa các đoạn văn"
          className={`no-print absolute -left-6 top-1/2 -translate-y-1/2 w-5 h-6 rounded flex items-center justify-center bg-white border border-workspace-border shadow-sm text-slate-400 hover:text-workspace-primary cursor-move transition-opacity ${
            selected ? "opacity-100" : "opacity-0 group-hover:opacity-100"
          }`}
        >
          <GripVertical className="w-3.5 h-3.5" />
        </div>

        {/* Direct resize handles when selected */}
        {selected && isLine && (
          <>
            <button
              type="button"
              aria-label="Kéo đầu trái để đổi độ dài"
              onPointerDown={(e) => startDrag("resize-left", e)}
              className="no-print absolute -left-2 top-1/2 -translate-y-1/2 w-3.5 h-3.5 rounded-full bg-white border-2 border-workspace-primary shadow cursor-ew-resize"
            />
            <button
              type="button"
              aria-label="Kéo đầu phải để đổi độ dài"
              onPointerDown={(e) => startDrag("resize-right", e)}
              className="no-print absolute -right-2 top-1/2 -translate-y-1/2 w-3.5 h-3.5 rounded-full bg-white border-2 border-workspace-primary shadow cursor-ew-resize"
            />
          </>
        )}

        {selected && !isLine && (
          <>
            <button
              type="button"
              aria-label="Kéo cạnh phải để đổi chiều rộng"
              onPointerDown={(e) => startDrag("resize-right", e)}
              className="no-print absolute -right-1.5 top-1/2 -translate-y-1/2 w-2.5 h-6 rounded-full bg-white border-2 border-workspace-primary shadow cursor-ew-resize"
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

      {/* Compact inspector bar above selected shape */}
      {selected && (
        <div
          className="no-print absolute -top-11 left-1/2 -translate-x-1/2 z-30 flex items-center gap-1.5 bg-white border border-workspace-border rounded-lg shadow-lg px-2 py-1 text-[11px] whitespace-nowrap"
          onClick={(e) => e.stopPropagation()}
          onPointerDown={(e) => e.stopPropagation()}
        >
          {!isLine && (
            <>
              <input
                type="text"
                value={attrs.label}
                onChange={(e) => updateAttributes({ label: e.target.value })}
                placeholder="Nhãn..."
                className="w-24 h-6 px-1.5 rounded border border-workspace-border text-[11px] text-workspace-ink focus:outline-none focus:ring-1 focus:ring-workspace-primary"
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

          {offsetX !== 0 && (
            <button
              type="button"
              onClick={() => updateAttributes({ offsetX: 0 })}
              title="Đặt lại độ lệch ngang"
              className="w-6 h-6 rounded flex items-center justify-center text-workspace-muted hover:bg-slate-100"
            >
              <RotateCcw className="w-3 h-3" />
            </button>
          )}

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
    </NodeViewWrapper>
  );
}
