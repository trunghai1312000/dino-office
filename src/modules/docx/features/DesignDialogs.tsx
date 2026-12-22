import { useEffect, useState } from "react";
import { Check } from "lucide-react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";
import { WATERMARK_PRESETS } from "@/modules/docx/features/designPresets";
import type {
  DocxPageBorderConfig,
  DocxWatermarkConfig,
} from "@/modules/docx/types";

/* ---------------------------- Watermark Dialog ---------------------------- */

export function WatermarkDialog({
  open,
  initial,
  onApply,
  onClose,
}: {
  open: boolean;
  initial: DocxWatermarkConfig | null | undefined;
  onApply: (watermark: DocxWatermarkConfig | null) => void;
  onClose: () => void;
}) {
  const [enabled, setEnabled] = useState(Boolean(initial?.text));
  const [text, setText] = useState(initial?.text ?? "BẢN NHÁP");
  const [color, setColor] = useState(initial?.color ?? "#94A3B8");
  const [fontSizePt, setFontSizePt] = useState(initial?.fontSizePt ?? 64);
  const [opacity, setOpacity] = useState(Math.round((initial?.opacity ?? 0.22) * 100));
  const [diagonal, setDiagonal] = useState(initial?.diagonal ?? true);
  const [fontFamily, setFontFamily] = useState(initial?.fontFamily ?? "Arial");

  useEffect(() => {
    if (!open) return;
    setEnabled(Boolean(initial?.text));
    setText(initial?.text ?? "BẢN NHÁP");
    setColor(initial?.color ?? "#94A3B8");
    setFontSizePt(initial?.fontSizePt ?? 64);
    setOpacity(Math.round((initial?.opacity ?? 0.22) * 100));
    setDiagonal(initial?.diagonal ?? true);
    setFontFamily(initial?.fontFamily ?? "Arial");
  }, [open, initial]);

  const apply = () => {
    if (!enabled || !text.trim()) {
      onApply(null);
    } else {
      onApply({
        text: text.trim(),
        color,
        fontSizePt: Math.max(24, Math.min(120, Number(fontSizePt) || 64)),
        opacity: Math.max(0.05, Math.min(0.6, opacity / 100)),
        diagonal,
        fontFamily,
      });
    }
    onClose();
  };

  return (
    <Modal
      open={open}
      title="Hình mờ (Watermark)"
      description="Thêm chữ mờ chìm phía sau nội dung trang giấy (hiển thị cả khi in / xuất PDF)."
      onClose={onClose}
      footer={
        <>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button variant="primary" size="sm" icon={<Check className="w-3.5 h-3.5" />} onClick={apply}>
            Áp dụng
          </Button>
        </>
      }
    >
      <div className="space-y-3 text-xs">
        <div className="flex gap-4">
          <label className="flex items-center gap-1.5 cursor-pointer">
            <input type="radio" name="wm-on" checked={!enabled} onChange={() => setEnabled(false)} />
            Không dùng hình mờ
          </label>
          <label className="flex items-center gap-1.5 cursor-pointer">
            <input type="radio" name="wm-on" checked={enabled} onChange={() => setEnabled(true)} />
            Hình mờ văn bản
          </label>
        </div>

        <fieldset disabled={!enabled} className="space-y-3 disabled:opacity-45">
          <div>
            <span className="block mb-1 font-medium text-slate-700">Mẫu nhanh</span>
            <div className="flex flex-wrap gap-1.5">
              {WATERMARK_PRESETS.map((p) => (
                <button
                  key={p}
                  type="button"
                  onClick={() => setText(p)}
                  className={`px-2 py-1 rounded border text-[11px] ${
                    text === p
                      ? "border-blue-500 bg-blue-50 text-blue-700 font-medium"
                      : "border-slate-200 hover:bg-slate-50"
                  }`}
                >
                  {p}
                </button>
              ))}
            </div>
          </div>

          <label className="block">
            <span className="block mb-1 font-medium">Nội dung chữ mờ</span>
            <input
              className="h-8 w-full px-2.5 rounded-lg border border-workspace-border"
              value={text}
              onChange={(e) => setText(e.target.value)}
            />
          </label>

          <div className="grid grid-cols-3 gap-2">
            <label className="block">
              <span className="block mb-1 font-medium">Phông chữ</span>
              <select
                className="h-8 w-full px-2 rounded-lg border border-workspace-border bg-white"
                value={fontFamily}
                onChange={(e) => setFontFamily(e.target.value)}
              >
                <option value="Arial">Arial</option>
                <option value="Times New Roman">Times New Roman</option>
                <option value="Be Vietnam Pro">Be Vietnam Pro</option>
                <option value="Calibri">Calibri</option>
              </select>
            </label>
            <label className="block">
              <span className="block mb-1 font-medium">Cỡ chữ (pt)</span>
              <input
                type="number"
                min={24}
                max={120}
                className="h-8 w-full px-2 rounded-lg border border-workspace-border"
                value={fontSizePt}
                onChange={(e) => setFontSizePt(Number(e.target.value))}
              />
            </label>
            <label className="block">
              <span className="block mb-1 font-medium">Màu sắc</span>
              <input
                type="color"
                className="h-8 w-full rounded-lg border border-workspace-border p-0.5"
                value={color}
                onChange={(e) => setColor(e.target.value)}
              />
            </label>
          </div>

          <div className="flex items-center justify-between gap-4">
            <label className="flex-1 flex items-center gap-2">
              <span className="font-medium shrink-0">Độ mờ: {opacity}%</span>
              <input
                type="range"
                min={5}
                max={60}
                value={opacity}
                onChange={(e) => setOpacity(Number(e.target.value))}
                className="flex-1 accent-blue-600"
              />
            </label>
            <div className="flex gap-3">
              <label className="flex items-center gap-1 cursor-pointer">
                <input type="radio" name="wm-dir" checked={diagonal} onChange={() => setDiagonal(true)} />
                Chéo
              </label>
              <label className="flex items-center gap-1 cursor-pointer">
                <input type="radio" name="wm-dir" checked={!diagonal} onChange={() => setDiagonal(false)} />
                Ngang
              </label>
            </div>
          </div>
        </fieldset>
      </div>
    </Modal>
  );
}

/* --------------------------- Page Border Dialog --------------------------- */

export function PageBorderDialog({
  open,
  initial,
  onApply,
  onClose,
}: {
  open: boolean;
  initial: DocxPageBorderConfig | null | undefined;
  onApply: (border: DocxPageBorderConfig | null) => void;
  onClose: () => void;
}) {
  const [enabled, setEnabled] = useState(Boolean(initial));
  const [style, setStyle] = useState<DocxPageBorderConfig["style"]>(initial?.style ?? "solid");
  const [widthPx, setWidthPx] = useState(initial?.widthPx ?? 2);
  const [color, setColor] = useState(initial?.color ?? "#0F172A");
  const [insetPx, setInsetPx] = useState(initial?.insetPx ?? 20);
  const [shadow, setShadow] = useState(Boolean(initial?.shadow));

  useEffect(() => {
    if (!open) return;
    setEnabled(Boolean(initial));
    setStyle(initial?.style ?? "solid");
    setWidthPx(initial?.widthPx ?? 2);
    setColor(initial?.color ?? "#0F172A");
    setInsetPx(initial?.insetPx ?? 20);
    setShadow(Boolean(initial?.shadow));
  }, [open, initial]);

  const apply = () => {
    if (!enabled) onApply(null);
    else onApply({ style, widthPx, color, insetPx, shadow });
    onClose();
  };

  return (
    <Modal
      open={open}
      title="Viền trang (Page Borders)"
      description="Đóng khung trang giấy theo kiểu đơn, đôi, nét đứt hoặc có đổ bóng."
      onClose={onClose}
      footer={
        <>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button variant="primary" size="sm" icon={<Check className="w-3.5 h-3.5" />} onClick={apply}>
            Áp dụng
          </Button>
        </>
      }
    >
      <div className="grid grid-cols-[1fr_140px] gap-4 text-xs">
        <div className="space-y-3">
          <div className="flex gap-2">
            <button
              type="button"
              onClick={() => setEnabled(false)}
              className={`px-3 h-8 rounded-lg border ${!enabled ? "border-blue-500 bg-blue-50 text-blue-700 font-medium" : "border-slate-200"}`}
            >
              Không viền
            </button>
            <button
              type="button"
              onClick={() => {
                setEnabled(true);
                setShadow(false);
              }}
              className={`px-3 h-8 rounded-lg border ${enabled && !shadow ? "border-blue-500 bg-blue-50 text-blue-700 font-medium" : "border-slate-200"}`}
            >
              Khung hộp
            </button>
            <button
              type="button"
              onClick={() => {
                setEnabled(true);
                setShadow(true);
              }}
              className={`px-3 h-8 rounded-lg border ${enabled && shadow ? "border-blue-500 bg-blue-50 text-blue-700 font-medium" : "border-slate-200"}`}
            >
              Đổ bóng
            </button>
          </div>

          <fieldset disabled={!enabled} className="grid grid-cols-2 gap-2.5 disabled:opacity-45">
            <label className="block">
              <span className="block mb-1 font-medium">Kiểu nét</span>
              <select
                className="h-8 w-full px-2 rounded-lg border border-workspace-border bg-white"
                value={style}
                onChange={(e) => setStyle(e.target.value as DocxPageBorderConfig["style"])}
              >
                <option value="solid">Nét liền</option>
                <option value="double">Nét đôi</option>
                <option value="dashed">Nét đứt</option>
                <option value="dotted">Nét chấm</option>
              </select>
            </label>
            <label className="block">
              <span className="block mb-1 font-medium">Độ dày (px)</span>
              <select
                className="h-8 w-full px-2 rounded-lg border border-workspace-border bg-white"
                value={widthPx}
                onChange={(e) => setWidthPx(Number(e.target.value))}
              >
                {[1, 2, 3, 4, 6].map((w) => (
                  <option key={w} value={w}>
                    {w}px
                  </option>
                ))}
              </select>
            </label>
            <label className="block">
              <span className="block mb-1 font-medium">Màu viền</span>
              <input
                type="color"
                className="h-8 w-full rounded-lg border border-workspace-border p-0.5"
                value={color}
                onChange={(e) => setColor(e.target.value)}
              />
            </label>
            <label className="block">
              <span className="block mb-1 font-medium">Khoảng cách mép (px)</span>
              <input
                type="number"
                min={8}
                max={48}
                className="h-8 w-full px-2 rounded-lg border border-workspace-border"
                value={insetPx}
                onChange={(e) => setInsetPx(Number(e.target.value))}
              />
            </label>
          </fieldset>
        </div>

        {/* Mini paper preview */}
        <div className="bg-slate-100 rounded-lg p-3 flex items-center justify-center">
          <div className="w-24 h-32 bg-white shadow-sm relative">
            {enabled && (
              <div
                style={{
                  position: "absolute",
                  inset: Math.min(18, Math.max(4, Math.round(insetPx / 3))),
                  border: `${Math.min(4, widthPx)}px ${style} ${color}`,
                  boxShadow: shadow ? "2px 2px 0 rgba(15,23,42,0.35)" : undefined,
                }}
              />
            )}
          </div>
        </div>
      </div>
    </Modal>
  );
}

/* ------------------------ Borders & Shading Dialog ------------------------ */

const SHADING_COLORS = [
  "#FFFFFF",
  "#F1F5F9",
  "#EFF6FF",
  "#ECFDF5",
  "#FEFCE8",
  "#FFF7ED",
  "#FEF2F2",
  "#F5F3FF",
];

export function BordersShadingDialog({
  open,
  onApply,
  onClose,
}: {
  open: boolean;
  onApply: (opts: {
    borderPreset: "none" | "box" | "bottom" | "left";
    shadingColor: string | null;
  }) => void;
  onClose: () => void;
}) {
  const [borderPreset, setBorderPreset] = useState<"none" | "box" | "bottom" | "left">("box");
  const [shadingColor, setShadingColor] = useState<string | null>(null);

  return (
    <Modal
      open={open}
      title="Viền & Tô nền đoạn văn"
      description="Áp dụng khung viền và màu nền cho đoạn văn đang chọn."
      onClose={onClose}
      footer={
        <>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            icon={<Check className="w-3.5 h-3.5" />}
            onClick={() => {
              onApply({ borderPreset, shadingColor });
              onClose();
            }}
          >
            Áp dụng
          </Button>
        </>
      }
    >
      <div className="space-y-4 text-xs">
        <div>
          <span className="block mb-1.5 font-medium">Kiểu viền đoạn văn</span>
          <div className="grid grid-cols-4 gap-2">
            {(
              [
                ["none", "Không viền"],
                ["box", "Khung hộp"],
                ["bottom", "Gạch dưới"],
                ["left", "Vạch trái"],
              ] as const
            ).map(([id, label]) => (
              <button
                key={id}
                type="button"
                onClick={() => setBorderPreset(id)}
                className={`h-9 rounded-lg border font-medium ${
                  borderPreset === id
                    ? "border-blue-500 bg-blue-50 text-blue-700"
                    : "border-slate-200 hover:bg-slate-50"
                }`}
              >
                {label}
              </button>
            ))}
          </div>
        </div>

        <div>
          <span className="block mb-1.5 font-medium">Tô màu nền đoạn (Shading)</span>
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => setShadingColor(null)}
              className={`px-2.5 h-8 rounded-lg border text-[11px] ${
                shadingColor === null ? "border-blue-500 bg-blue-50 text-blue-700 font-medium" : "border-slate-200"
              }`}
            >
              Không tô màu
            </button>
            {SHADING_COLORS.map((hex) => (
              <button
                key={hex}
                type="button"
                title={hex}
                onClick={() => setShadingColor(hex)}
                style={{ backgroundColor: hex }}
                className={`w-7 h-7 rounded-md border ${
                  shadingColor === hex ? "ring-2 ring-blue-500 border-blue-500" : "border-slate-300"
                }`}
              />
            ))}
          </div>
        </div>
      </div>
    </Modal>
  );
}
