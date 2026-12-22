import { useRef, useState } from "react";
import { Move, Settings2, SlidersHorizontal, Trash2 } from "lucide-react";
import { Dialog, btnGhost, btnPrimary, inputCls } from "@/modules/xlsx/ribbon/dialogs";
import type { SheetsApi } from "@/modules/xlsx/ribbon/sheetCommands";
import {
  readChartDataFromSheet,
  type WorkbookChartItem,
} from "@/modules/xlsx/features/chartEngine";
import { ChartSvgRenderer } from "@/modules/xlsx/features/ChartPanels";

export type ShapeKind = "rect" | "rounded" | "oval" | "arrow" | "line" | "textbox";

export interface WorkbookShapeItem {
  id: string;
  sheetId: string;
  kind: ShapeKind;
  text: string;
  fill: string;
  stroke: string;
  textColor: string;
  x: number;
  y: number;
  width: number;
  height: number;
  rotation: number;
  altText: string;
  hyperlink: string;
}

const SHAPE_LABELS: Record<ShapeKind, string> = {
  rect: "Hình chữ nhật",
  rounded: "Chữ nhật bo góc",
  oval: "Hình bầu dục / Tròn",
  arrow: "Mũi tên phải",
  line: "Đường thẳng",
  textbox: "Hộp văn bản",
};

/* --------------------------- Insert Shape Dialog -------------------------- */

export function InsertShapeDialog({
  onInsert,
  onClose,
}: {
  onInsert: (shape: Omit<WorkbookShapeItem, "id" | "sheetId" | "x" | "y" | "width" | "height">) => void;
  onClose: () => void;
}) {
  const [kind, setKind] = useState<ShapeKind>("rounded");
  const [text, setText] = useState("");
  const [fill, setFill] = useState("#EFF6FF");
  const [stroke, setStroke] = useState("#2563EB");
  const [textColor, setTextColor] = useState("#0F172A");

  return (
    <Dialog
      title="Chèn hình khối / Hộp văn bản"
      width={420}
      onClose={onClose}
      footer={
        <>
          <button type="button" className={btnGhost} onClick={onClose}>
            Hủy
          </button>
          <button
            type="button"
            className={btnPrimary}
            onClick={() => {
              onInsert({
                kind,
                text,
                fill,
                stroke,
                textColor,
                rotation: 0,
                altText: SHAPE_LABELS[kind],
                hyperlink: "",
              });
              onClose();
            }}
          >
            Chèn
          </button>
        </>
      }
    >
      <div className="space-y-3">
        <div className="grid grid-cols-3 gap-2">
          {(Object.keys(SHAPE_LABELS) as ShapeKind[]).map((sk) => (
            <button
              key={sk}
              type="button"
              onClick={() => setKind(sk)}
              className={`p-2 rounded-lg border text-[11px] font-medium transition-colors ${
                kind === sk
                  ? "border-emerald-600 bg-emerald-50 text-emerald-900"
                  : "border-slate-200 hover:bg-slate-50"
              }`}
            >
              {SHAPE_LABELS[sk]}
            </button>
          ))}
        </div>

        <label className="block">
          <span className="block mb-1 font-medium">Nội dung chữ bên trong (tùy chọn)</span>
          <input
            className={`${inputCls} w-full`}
            value={text}
            placeholder="Nhập ghi chú hoặc nhãn…"
            onChange={(e) => setText(e.target.value)}
          />
        </label>

        <div className="grid grid-cols-3 gap-2">
          <label className="block">
            <span className="block mb-1 text-[11px] font-medium">Màu nền</span>
            <input type="color" value={fill} onChange={(e) => setFill(e.target.value)} className="w-full h-7 rounded border" />
          </label>
          <label className="block">
            <span className="block mb-1 text-[11px] font-medium">Màu viền</span>
            <input type="color" value={stroke} onChange={(e) => setStroke(e.target.value)} className="w-full h-7 rounded border" />
          </label>
          <label className="block">
            <span className="block mb-1 text-[11px] font-medium">Màu chữ</span>
            <input type="color" value={textColor} onChange={(e) => setTextColor(e.target.value)} className="w-full h-7 rounded border" />
          </label>
        </div>
      </div>
    </Dialog>
  );
}

/* ------------------------ Visual Properties Dialog ------------------------ */

export function VisualPropertiesDialog({
  shape,
  onSave,
  onClose,
}: {
  shape: WorkbookShapeItem;
  onSave: (next: WorkbookShapeItem) => void;
  onClose: () => void;
}) {
  const [tab, setTab] = useState<"size" | "alt" | "link">("size");
  const [width, setWidth] = useState(String(Math.round(shape.width)));
  const [height, setHeight] = useState(String(Math.round(shape.height)));
  const [rotation, setRotation] = useState(String(Math.round(shape.rotation)));
  const [altText, setAltText] = useState(shape.altText);
  const [hyperlink, setHyperlink] = useState(shape.hyperlink);
  const [text, setText] = useState(shape.text);

  const apply = () => {
    onSave({
      ...shape,
      width: Math.max(40, Number(width) || shape.width),
      height: Math.max(24, Number(height) || shape.height),
      rotation: Number(rotation) || 0,
      altText: altText.trim(),
      hyperlink: hyperlink.trim(),
      text,
    });
    onClose();
  };

  return (
    <Dialog
      title="Kích thước & Thuộc tính hình khối"
      width={420}
      onClose={onClose}
      footer={
        <>
          <button type="button" className={btnGhost} onClick={onClose}>
            Hủy
          </button>
          <button type="button" className={btnPrimary} onClick={apply}>
            Áp dụng
          </button>
        </>
      }
    >
      <div className="flex gap-1 border-b border-slate-200 mb-3">
        {(
          [
            ["size", "Kích thước"],
            ["alt", "Văn bản thay thế"],
            ["link", "Siêu liên kết"],
          ] as const
        ).map(([id, label]) => (
          <button
            key={id}
            type="button"
            onClick={() => setTab(id)}
            className={`px-3 h-8 text-xs font-medium border-b-2 -mb-px ${
              tab === id ? "border-emerald-600 text-emerald-700" : "border-transparent text-slate-500"
            }`}
          >
            {label}
          </button>
        ))}
      </div>

      {tab === "size" && (
        <div className="grid grid-cols-2 gap-3">
          <label className="block">
            <span className="block mb-1 font-medium">Chiều rộng (px)</span>
            <input className={`${inputCls} w-full`} value={width} onChange={(e) => setWidth(e.target.value)} />
          </label>
          <label className="block">
            <span className="block mb-1 font-medium">Chiều cao (px)</span>
            <input className={`${inputCls} w-full`} value={height} onChange={(e) => setHeight(e.target.value)} />
          </label>
          <label className="block">
            <span className="block mb-1 font-medium">Góc xoay (°)</span>
            <input className={`${inputCls} w-full`} value={rotation} onChange={(e) => setRotation(e.target.value)} />
          </label>
          <label className="block">
            <span className="block mb-1 font-medium">Nội dung chữ</span>
            <input className={`${inputCls} w-full`} value={text} onChange={(e) => setText(e.target.value)} />
          </label>
        </div>
      )}
      {tab === "alt" && (
        <textarea
          rows={4}
          className="w-full p-2 rounded-md border border-slate-200 text-xs"
          value={altText}
          onChange={(e) => setAltText(e.target.value)}
          placeholder="Mô tả nội dung hình ảnh/hình khối cho người đọc màn hình…"
        />
      )}
      {tab === "link" && (
        <label className="block">
          <span className="block mb-1 font-medium">Địa chỉ liên kết (URL / tham chiếu nội bộ)</span>
          <input
            className={`${inputCls} w-full`}
            value={hyperlink}
            placeholder="https://example.com hoặc Sheet2!A1"
            onChange={(e) => setHyperlink(e.target.value)}
          />
        </label>
      )}
    </Dialog>
  );
}

/* ------------------------ Floating Visuals Overlay ------------------------ */

function DraggableBox({
  x,
  y,
  width,
  height,
  rotation = 0,
  onMoveResize,
  toolbar,
  children,
}: {
  x: number;
  y: number;
  width: number;
  height: number;
  rotation?: number;
  onMoveResize: (next: { x: number; y: number; width: number; height: number }) => void;
  toolbar: React.ReactNode;
  children: React.ReactNode;
}) {
  const dragRef = useRef<{
    mode: "move" | "resize";
    startX: number;
    startY: number;
    origX: number;
    origY: number;
    origW: number;
    origH: number;
  } | null>(null);

  const begin = (mode: "move" | "resize") => (e: React.PointerEvent) => {
    e.stopPropagation();
    (e.target as HTMLElement).setPointerCapture(e.pointerId);
    dragRef.current = {
      mode,
      startX: e.clientX,
      startY: e.clientY,
      origX: x,
      origY: y,
      origW: width,
      origH: height,
    };
  };

  const onMove = (e: React.PointerEvent) => {
    const d = dragRef.current;
    if (!d) return;
    const dx = e.clientX - d.startX;
    const dy = e.clientY - d.startY;
    if (d.mode === "move") {
      onMoveResize({
        x: Math.max(0, d.origX + dx),
        y: Math.max(0, d.origY + dy),
        width: d.origW,
        height: d.origH,
      });
    } else {
      onMoveResize({
        x: d.origX,
        y: d.origY,
        width: Math.max(120, d.origW + dx),
        height: Math.max(60, d.origH + dy),
      });
    }
  };

  const end = () => {
    dragRef.current = null;
  };

  return (
    <div
      style={{
        left: x,
        top: y,
        width,
        height,
        transform: rotation ? `rotate(${rotation}deg)` : undefined,
      }}
      className="group pointer-events-auto absolute rounded-lg shadow-md border border-slate-300 bg-white overflow-hidden select-none"
      onPointerMove={onMove}
      onPointerUp={end}
    >
      <div
        onPointerDown={begin("move")}
        className="absolute top-1 left-1 right-1 z-10 flex items-center justify-between px-1.5 py-0.5 rounded bg-slate-900/70 text-white opacity-0 group-hover:opacity-100 transition-opacity cursor-move text-[10px]"
      >
        <span className="inline-flex items-center gap-1">
          <Move className="w-3 h-3" />
          Kéo
        </span>
        <div className="flex items-center gap-1">{toolbar}</div>
      </div>

      {children}

      <div
        onPointerDown={begin("resize")}
        className="absolute right-0 bottom-0 w-3.5 h-3.5 cursor-nwse-resize opacity-0 group-hover:opacity-100 bg-emerald-600/80 rounded-tl"
        title="Kéo để thay đổi kích thước"
      />
    </div>
  );
}

export function WorkbookVisualsOverlay({
  api,
  activeSheetId,
  charts,
  shapes,
  onUpdateChart,
  onDeleteChart,
  onCustomizeChart,
  onUpdateShape,
  onDeleteShape,
  onEditShapeProps,
}: {
  api: SheetsApi;
  activeSheetId: string;
  charts: readonly WorkbookChartItem[];
  shapes: readonly WorkbookShapeItem[];
  onUpdateChart: (next: WorkbookChartItem) => void;
  onDeleteChart: (id: string) => void;
  onCustomizeChart: (id: string) => void;
  onUpdateShape: (next: WorkbookShapeItem) => void;
  onDeleteShape: (id: string) => void;
  onEditShapeProps: (shape: WorkbookShapeItem) => void;
}) {
  const sheetCharts = charts.filter((c) => c.sheetId === activeSheetId);
  const sheetShapes = shapes.filter((s) => s.sheetId === activeSheetId);
  if (sheetCharts.length === 0 && sheetShapes.length === 0) return null;

  return (
    <div className="pointer-events-none absolute inset-0 z-10 overflow-hidden no-print">
      {sheetCharts.map((chart) => {
        const data = readChartDataFromSheet(api, chart.sourceRange);
        return (
          <DraggableBox
            key={chart.id}
            x={chart.x}
            y={chart.y}
            width={chart.width}
            height={chart.height}
            onMoveResize={(rect) => onUpdateChart({ ...chart, ...rect })}
            toolbar={
              <>
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    onCustomizeChart(chart.id);
                  }}
                  className="p-0.5 hover:text-emerald-300"
                  title="Tùy chỉnh biểu đồ"
                >
                  <SlidersHorizontal className="w-3 h-3" />
                </button>
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    onDeleteChart(chart.id);
                  }}
                  className="p-0.5 hover:text-red-300"
                  title="Xóa biểu đồ"
                >
                  <Trash2 className="w-3 h-3" />
                </button>
              </>
            }
          >
            {data ? (
              <ChartSvgRenderer
                kind={chart.kind}
                data={data}
                paletteId={chart.paletteId}
                title={chart.title}
                legendPos={chart.legendPos}
                showLabels={chart.showLabels}
                showGridlines={chart.showGridlines}
                width={chart.width}
                height={chart.height}
              />
            ) : (
              <div className="w-full h-full flex items-center justify-center text-xs text-slate-400 p-3 text-center">
                Không đọc được dữ liệu từ {chart.sourceRange}
              </div>
            )}
          </DraggableBox>
        );
      })}

      {sheetShapes.map((shape) => (
        <DraggableBox
          key={shape.id}
          x={shape.x}
          y={shape.y}
          width={shape.width}
          height={shape.height}
          rotation={shape.rotation}
          onMoveResize={(rect) => onUpdateShape({ ...shape, ...rect })}
          toolbar={
            <>
              <button
                type="button"
                onClick={(e) => {
                  e.stopPropagation();
                  onEditShapeProps(shape);
                }}
                className="p-0.5 hover:text-emerald-300"
                title="Thuộc tính hình khối"
              >
                <Settings2 className="w-3 h-3" />
              </button>
              <button
                type="button"
                onClick={(e) => {
                  e.stopPropagation();
                  onDeleteShape(shape.id);
                }}
                className="p-0.5 hover:text-red-300"
                title="Xóa hình khối"
              >
                <Trash2 className="w-3 h-3" />
              </button>
            </>
          }
        >
          <div className="w-full h-full flex items-center justify-center p-1 relative">
            <svg viewBox="0 0 100 60" preserveAspectRatio="none" className="w-full h-full">
              {shape.kind === "rect" && (
                <rect x={2} y={2} width={96} height={56} fill={shape.fill} stroke={shape.stroke} strokeWidth={2} />
              )}
              {shape.kind === "rounded" && (
                <rect x={2} y={2} width={96} height={56} rx={10} fill={shape.fill} stroke={shape.stroke} strokeWidth={2} />
              )}
              {shape.kind === "oval" && (
                <ellipse cx={50} cy={30} rx={48} ry={28} fill={shape.fill} stroke={shape.stroke} strokeWidth={2} />
              )}
              {shape.kind === "arrow" && (
                <polygon points="2,18 65,18 65,6 98,30 65,54 65,42 2,42" fill={shape.fill} stroke={shape.stroke} strokeWidth={2} />
              )}
              {shape.kind === "line" && (
                <line x1={2} y1={30} x2={98} y2={30} stroke={shape.stroke} strokeWidth={3} />
              )}
              {shape.kind === "textbox" && (
                <rect x={2} y={2} width={96} height={56} fill={shape.fill} stroke={shape.stroke} strokeWidth={1.5} strokeDasharray="4 2" />
              )}
            </svg>
            {shape.text && (
              <span
                style={{ color: shape.textColor }}
                className="absolute inset-2 flex items-center justify-center text-xs font-medium text-center break-words overflow-hidden"
              >
                {shape.text}
              </span>
            )}
          </div>
        </DraggableBox>
      ))}
    </div>
  );
}
