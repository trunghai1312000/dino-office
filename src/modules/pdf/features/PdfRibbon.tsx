import { useState, type ReactNode } from "react";
import {
  CheckSquare,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  ChevronUp,
  Crop,
  Eraser,
  FileDiff,
  FileSpreadsheet,
  FileText,
  Flame,
  FormInput,
  Hash,
  Highlighter,
  Info,
  Maximize2,
  Merge,
  MessageSquarePlus,
  Minus,
  Moon,
  MousePointer2,
  Paperclip,
  PenTool,
  Plus,
  RotateCw,
  Ruler,
  Scissors,
  Search,
  ShieldAlert,
  Stamp,
  Strikethrough,
  Sun,
  Underline,
  X,
} from "lucide-react";
import type { PdfToolMode } from "@/modules/pdf/features/pdfAnnotationsEngine";

export type PdfRibbonTab = "view" | "annotate" | "forms" | "organize" | "pro";

interface PdfRibbonProps {
  currentPage: number;
  totalPages: number;
  pageInput: string;
  zoomPercent: number;
  nightMode: boolean;
  tool: PdfToolMode;
  color: string;
  overlayCount: number;
  redactionCount: number;
  noteCount: number;
  searchOpen: boolean;
  searchQuery: string;
  searchCount: number;
  activeMatchIdx: number;
  hasNoTextLayer: boolean;
  onChangePageInput: (v: string) => void;
  onSubmitPageJump: (e?: React.FormEvent) => void;
  onStepPage: (delta: number) => void;
  onChangeZoom: (z: number) => void;
  onFitWidth: () => void;
  onRotateView: () => void;
  onToggleNightMode: () => void;
  onChangeTool: (tool: PdfToolMode) => void;
  onChangeColor: (hex: string) => void;
  onOpenSignatureDialog: () => void;
  onBurnOverlays: () => void;
  onAutoScanRedact: () => void;
  onClearOverlays: () => void;
  onToggleComments: () => void;
  onToggleForms: () => void;
  onToggleCompare: () => void;
  onToggleAttachments: () => void;
  onOpenMerge: () => void;
  onOpenSplit: () => void;
  onOpenRotate: () => void;
  onOpenConvertDocx: () => void;
  onOpenConvertXlsx: () => void;
  onOpenStamp: () => void;
  onOpenBates: () => void;
  onOpenCrop: () => void;
  onOpenMeasureScale: () => void;
  onOpenProperties: () => void;
  onToggleSearch: (open: boolean) => void;
  onChangeSearchQuery: (q: string) => void;
  onStepMatch: (dir: 1 | -1) => void;
}

const COLORS = ["#FACC15", "#EF4444", "#2563EB", "#16A34A", "#0F172A"];
const ZOOM_PRESETS = [50, 75, 100, 125, 150, 200];

function Group({ label, children }: { label: string; children: ReactNode }) {
  return (
    <div className="flex flex-col justify-between px-3 border-r border-slate-200/90 last:border-r-0 shrink-0">
      <div className="flex items-center gap-1.5 min-h-[58px]">{children}</div>
      <span className="text-[11px] font-medium text-slate-500 text-center leading-none pt-1 select-none">
        {label}
      </span>
    </div>
  );
}

function BigBtn({
  icon,
  label,
  active,
  danger,
  disabled,
  title,
  onClick,
}: {
  icon: ReactNode;
  label: string;
  active?: boolean;
  danger?: boolean;
  disabled?: boolean;
  title?: string;
  onClick: () => void;
}) {
  return (
    <button
      type="button"
      title={title ?? label}
      disabled={disabled}
      onClick={onClick}
      className={`h-[56px] min-w-[54px] px-2.5 rounded-lg flex flex-col items-center justify-center gap-1.5 text-[11.5px] font-medium leading-tight whitespace-nowrap transition-colors disabled:opacity-35 disabled:cursor-not-allowed [&_svg]:w-[18px] [&_svg]:h-[18px] ${
        active
          ? danger
            ? "bg-red-50 text-red-700 ring-1 ring-red-300"
            : "bg-blue-50 text-workspace-primary ring-1 ring-blue-200"
          : danger
            ? "text-red-700 hover:bg-red-50"
            : "text-workspace-ink hover:bg-slate-100"
      }`}
    >
      {icon}
      <span>{label}</span>
    </button>
  );
}

export function PdfRibbon(props: PdfRibbonProps) {
  const [tab, setTab] = useState<PdfRibbonTab>("annotate");
  const [collapsed, setCollapsed] = useState(false);

  const tabs: Array<{ id: PdfRibbonTab; label: string }> = [
    { id: "view", label: "Xem" },
    { id: "annotate", label: "Chú thích" },
    { id: "forms", label: "Biểu mẫu" },
    { id: "organize", label: "Tổ chức & Chuyển đổi" },
    { id: "pro", label: "Công cụ Pro" },
  ];

  return (
    <div className="no-print shrink-0 bg-white border-b border-workspace-border select-none">
      {/* Tab Bar */}
      <div className="h-10 px-3 border-b border-slate-100 flex items-center justify-between gap-2">
        <div className="flex items-center gap-1 overflow-x-auto">
          {tabs.map((t) => {
            const active = tab === t.id;
            return (
              <button
                key={t.id}
                type="button"
                onClick={() => {
                  setTab(t.id);
                  if (collapsed) setCollapsed(false);
                }}
                onDoubleClick={() => setCollapsed((v) => !v)}
                className={`relative h-10 px-3.5 text-[13px] font-medium whitespace-nowrap transition-colors ${
                  active
                    ? "text-red-600 font-semibold"
                    : "text-workspace-muted hover:text-workspace-ink"
                }`}
              >
                {t.label}
                {active && !collapsed && (
                  <span className="absolute left-2 right-2 bottom-0 h-[2.5px] rounded-t bg-red-600" />
                )}
              </button>
            );
          })}
        </div>

        {/* Always-accessible page nav & search */}
        <div className="flex items-center gap-2 shrink-0">
          <div className="flex items-center gap-1">
            <button
              type="button"
              disabled={props.currentPage <= 1}
              onClick={() => props.onStepPage(-1)}
              className="w-7 h-7 rounded flex items-center justify-center hover:bg-slate-100 disabled:opacity-30"
            >
              <ChevronLeft className="w-4 h-4" />
            </button>
            <form onSubmit={props.onSubmitPageJump} className="flex items-center gap-1">
              <input
                type="text"
                inputMode="numeric"
                value={props.pageInput}
                onChange={(e) => props.onChangePageInput(e.target.value)}
                onBlur={() => props.onSubmitPageJump()}
                className="w-10 h-6 text-center text-xs font-semibold tabular-nums rounded border border-workspace-border"
              />
              <span className="text-xs text-workspace-muted tabular-nums">
                / {props.totalPages}
              </span>
            </form>
            <button
              type="button"
              disabled={props.currentPage >= props.totalPages}
              onClick={() => props.onStepPage(1)}
              className="w-7 h-7 rounded flex items-center justify-center hover:bg-slate-100 disabled:opacity-30"
            >
              <ChevronRight className="w-4 h-4" />
            </button>
          </div>

          {!props.searchOpen ? (
            <button
              type="button"
              onClick={() => props.onToggleSearch(true)}
              className="h-7 px-2 rounded hover:bg-slate-100 text-xs text-workspace-muted flex items-center gap-1"
            >
              <Search className="w-3.5 h-3.5" /> Tìm
            </button>
          ) : (
            <div className="flex items-center gap-1 bg-slate-50 border border-workspace-border rounded-lg px-2 h-7">
              <Search className="w-3 h-3 text-slate-400" />
              <input
                type="text"
                value={props.searchQuery}
                onChange={(e) => props.onChangeSearchQuery(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === "Enter") {
                    e.preventDefault();
                    props.onStepMatch(e.shiftKey ? -1 : 1);
                  } else if (e.key === "Escape") {
                    props.onToggleSearch(false);
                  }
                }}
                placeholder="Tìm chữ..."
                className="w-24 bg-transparent text-xs focus:outline-none"
              />
              {props.searchQuery.trim() && (
                <span className="text-[10px] text-workspace-muted tabular-nums">
                  {props.hasNoTextLayer
                    ? "Ảnh"
                    : props.searchCount > 0
                      ? `${props.activeMatchIdx + 1}/${props.searchCount}`
                      : "0"}
                </span>
              )}
              <button
                type="button"
                disabled={props.searchCount === 0}
                onClick={() => props.onStepMatch(-1)}
                className="p-0.5 disabled:opacity-30"
              >
                <ChevronUp className="w-3.5 h-3.5" />
              </button>
              <button
                type="button"
                disabled={props.searchCount === 0}
                onClick={() => props.onStepMatch(1)}
                className="p-0.5 disabled:opacity-30"
              >
                <ChevronDown className="w-3.5 h-3.5" />
              </button>
              <button
                type="button"
                onClick={() => props.onToggleSearch(false)}
                className="p-0.5"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            </div>
          )}

          <button
            type="button"
            onClick={() => setCollapsed((v) => !v)}
            className="h-7 px-1.5 rounded text-slate-400 hover:bg-slate-100"
          >
            {collapsed ? <ChevronDown className="w-4 h-4" /> : <ChevronUp className="w-4 h-4" />}
          </button>
        </div>
      </div>

      {/* Ribbon Body */}
      {!collapsed && (
        <div className="px-3 py-2 flex items-stretch overflow-x-auto min-h-[84px]">
          {tab === "view" && (
            <>
              <Group label="Thu phóng">
                <BigBtn
                  icon={<Minus />}
                  label="Thu nhỏ"
                  onClick={() => props.onChangeZoom(Math.max(50, props.zoomPercent - 25))}
                />
                <select
                  value={ZOOM_PRESETS.includes(props.zoomPercent) ? props.zoomPercent : ""}
                  onChange={(e) => {
                    const v = Number(e.target.value);
                    if (v) props.onChangeZoom(v);
                  }}
                  className="h-8 px-2 rounded border border-workspace-border bg-white text-xs font-semibold tabular-nums"
                >
                  {!ZOOM_PRESETS.includes(props.zoomPercent) && (
                    <option value="">{props.zoomPercent}%</option>
                  )}
                  {ZOOM_PRESETS.map((z) => (
                    <option key={z} value={z}>
                      {z}%
                    </option>
                  ))}
                </select>
                <BigBtn
                  icon={<Plus />}
                  label="Phóng to"
                  onClick={() => props.onChangeZoom(Math.min(200, props.zoomPercent + 25))}
                />
                <BigBtn
                  icon={<Maximize2 />}
                  label="Vừa ngang"
                  onClick={props.onFitWidth}
                />
              </Group>
              <Group label="Hiển thị">
                <BigBtn
                  icon={<RotateCw />}
                  label="Xoay xem"
                  onClick={props.onRotateView}
                />
                <BigBtn
                  icon={props.nightMode ? <Sun className="text-amber-500" /> : <Moon />}
                  label={props.nightMode ? "Chế độ sáng" : "Ban đêm"}
                  active={props.nightMode}
                  onClick={props.onToggleNightMode}
                />
              </Group>
            </>
          )}

          {tab === "annotate" && (
            <>
              <Group label="Chọn & Đánh dấu">
                <BigBtn
                  icon={<MousePointer2 />}
                  label="Con trỏ"
                  active={props.tool === "select"}
                  onClick={() => props.onChangeTool("select")}
                />
                <BigBtn
                  icon={<Highlighter className="text-amber-500" />}
                  label="Tô sáng"
                  active={props.tool === "highlight"}
                  onClick={() => props.onChangeTool("highlight")}
                />
                <BigBtn
                  icon={<Underline className="text-blue-600" />}
                  label="Gạch chân"
                  active={props.tool === "underline"}
                  onClick={() => props.onChangeTool("underline")}
                />
                <BigBtn
                  icon={<Strikethrough className="text-rose-600" />}
                  label="Gạch ngang"
                  active={props.tool === "strikeout"}
                  onClick={() => props.onChangeTool("strikeout")}
                />
              </Group>

              <Group label="Vẽ tay & Màu">
                <BigBtn
                  icon={<PenTool className="text-blue-700" />}
                  label="Bút mực"
                  active={props.tool === "pen"}
                  onClick={() => props.onChangeTool("pen")}
                />
                <BigBtn
                  icon={<Highlighter className="text-yellow-500" />}
                  label="Dạ quang"
                  active={props.tool === "highlighter"}
                  onClick={() => props.onChangeTool("highlighter")}
                />
                <BigBtn
                  icon={<Eraser className="text-slate-600" />}
                  label="Tẩy nét"
                  active={props.tool === "eraser"}
                  onClick={() => props.onChangeTool("eraser")}
                />
                <div className="flex flex-col gap-1 px-1">
                  <div className="flex gap-1">
                    {COLORS.map((hex) => (
                      <button
                        key={hex}
                        type="button"
                        onClick={() => props.onChangeColor(hex)}
                        style={{ backgroundColor: hex }}
                        className={`w-5 h-5 rounded-full border ${
                          props.color === hex ? "ring-2 ring-blue-500 border-white" : "border-slate-300"
                        }`}
                      />
                    ))}
                  </div>
                  <span className="text-[10px] text-slate-400 text-center">Màu nét</span>
                </div>
              </Group>

              <Group label="Ghi chú & Ký tên">
                <BigBtn
                  icon={<MessageSquarePlus className="text-amber-500" />}
                  label="Ghi chú"
                  active={props.tool === "note"}
                  onClick={() => props.onChangeTool("note")}
                />
                <BigBtn
                  icon={<MessageSquarePlus className="text-slate-600" />}
                  label={props.noteCount > 0 ? `DS ghi (${props.noteCount})` : "DS ghi chú"}
                  onClick={props.onToggleComments}
                />
                <BigBtn
                  icon={<PenTool className="text-emerald-600" />}
                  label="Ký tên"
                  title="Vẽ tay, gõ chữ ký hoặc chèn ảnh chữ ký"
                  onClick={props.onOpenSignatureDialog}
                />
              </Group>

              <Group label="Lưu lớp vẽ">
                <BigBtn
                  icon={<Flame className="text-orange-600" />}
                  label={props.overlayCount > 0 ? `Ghi cứng (${props.overlayCount})` : "Ghi vào PDF"}
                  disabled={props.overlayCount === 0}
                  onClick={props.onBurnOverlays}
                />
                <BigBtn
                  icon={<Eraser className="text-slate-500" />}
                  label="Xóa lớp"
                  disabled={props.overlayCount === 0}
                  onClick={props.onClearOverlays}
                />
              </Group>
            </>
          )}

          {tab === "forms" && (
            <>
              <Group label="Thiết kế biểu mẫu">
                <BigBtn
                  icon={<FormInput className="text-blue-600" />}
                  label="Ô nhập chữ"
                  active={props.tool === "form-text"}
                  onClick={() => props.onChangeTool("form-text")}
                />
                <BigBtn
                  icon={<CheckSquare className="text-emerald-600" />}
                  label="Hộp kiểm"
                  active={props.tool === "form-checkbox"}
                  onClick={() => props.onChangeTool("form-checkbox")}
                />
                <BigBtn
                  icon={<FormInput className="text-slate-700" />}
                  label="Bảng biểu mẫu"
                  onClick={props.onToggleForms}
                />
              </Group>
            </>
          )}

          {tab === "organize" && (
            <>
              <Group label="Trang PDF">
                <BigBtn icon={<Merge className="text-blue-600" />} label="Gộp PDF" onClick={props.onOpenMerge} />
                <BigBtn icon={<Scissors className="text-indigo-600" />} label="Tách trang" onClick={props.onOpenSplit} />
                <BigBtn icon={<RotateCw className="text-slate-700" />} label="Xoay trang" onClick={props.onOpenRotate} />
                <BigBtn icon={<Crop className="text-emerald-600" />} label="Cắt lề" onClick={props.onOpenCrop} />
              </Group>
              <Group label="Chuyển đổi">
                <BigBtn
                  icon={<FileText className="text-blue-700" />}
                  label="PDF → Word"
                  onClick={props.onOpenConvertDocx}
                />
                <BigBtn
                  icon={<FileSpreadsheet className="text-emerald-700" />}
                  label="PDF → Excel"
                  onClick={props.onOpenConvertXlsx}
                />
              </Group>
            </>
          )}

          {tab === "pro" && (
            <>
              <Group label="Dấu & Đánh số">
                <BigBtn icon={<Stamp className="text-red-600" />} label="Dấu / Watermark" onClick={props.onOpenStamp} />
                <BigBtn icon={<Hash className="text-slate-700" />} label="Số Bates" onClick={props.onOpenBates} />
              </Group>
              <Group label="Bôi đen bảo mật">
                <BigBtn
                  icon={<ShieldAlert className="text-red-600" />}
                  label={props.redactionCount > 0 ? `Bôi đen (${props.redactionCount})` : "Bôi đen"}
                  active={props.tool === "redact"}
                  danger
                  onClick={() => props.onChangeTool("redact")}
                />
                <BigBtn
                  icon={<Search className="text-red-600" />}
                  label="Quét CCCD/SĐT"
                  danger
                  onClick={props.onAutoScanRedact}
                />
                <BigBtn
                  icon={<Flame className="text-red-600" />}
                  label="Đốt vĩnh viễn"
                  danger
                  disabled={props.overlayCount === 0}
                  onClick={props.onBurnOverlays}
                />
              </Group>
              <Group label="Kiểm tra & Hồ sơ">
                <BigBtn
                  icon={<Ruler className="text-blue-600" />}
                  label="Đo khoảng cách"
                  active={props.tool === "measure"}
                  onClick={() => props.onChangeTool("measure")}
                />
                <BigBtn
                  icon={<Ruler className="text-slate-600" />}
                  label="Tỉ lệ đo"
                  onClick={props.onOpenMeasureScale}
                />
                <BigBtn
                  icon={<FileDiff className="text-indigo-600" />}
                  label="So sánh PDF"
                  onClick={props.onToggleCompare}
                />
                <BigBtn
                  icon={<Paperclip className="text-slate-700" />}
                  label="Đính kèm"
                  onClick={props.onToggleAttachments}
                />
                <BigBtn
                  icon={<Info className="text-slate-700" />}
                  label="Thuộc tính"
                  onClick={props.onOpenProperties}
                />
              </Group>
            </>
          )}
        </div>
      )}
    </div>
  );
}
