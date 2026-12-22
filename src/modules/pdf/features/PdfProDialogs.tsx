import { useEffect, useState } from "react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";
import type {
  PdfMeasureUnit,
  PdfMetadataInfo,
} from "@/modules/pdf/features/pdfProEngine";
import type {
  PdfConvertProgress,
  PdfOcrEngineChoice,
} from "@/modules/pdf/features/pdfConvertEngine";
import type { PdfOcrLang } from "@/modules/pdf/features/pdfOcrEngine";

// ================= Stamp / Watermark / Header-Footer Dialog =================

const STAMP_PRESETS = ["ĐÃ DUYỆT", "BẢO MẬT", "BẢN NHÁP", "SAO Y BẢN CHÍNH", "KHẨN"];

interface StampWatermarkDialogProps {
  open: boolean;
  totalPages: number;
  currentPage: number;
  onClose: () => void;
  onApply: (opts: {
    kind: "stamp" | "watermark" | "header" | "footer";
    text: string;
    color: string;
    opacity: number;
    pageNumbers?: number[];
    includePageNumber: boolean;
  }) => Promise<void>;
}

export function StampWatermarkDialog({
  open,
  totalPages,
  currentPage,
  onClose,
  onApply,
}: StampWatermarkDialogProps) {
  const [kind, setKind] = useState<"stamp" | "watermark" | "header" | "footer">("stamp");
  const [text, setText] = useState("ĐÃ DUYỆT");
  const [color, setColor] = useState("#DC2626");
  const [opacity, setOpacity] = useState(0.85);
  const [scope, setScope] = useState<"all" | "current">("all");
  const [includePageNumber, setIncludePageNumber] = useState(true);
  const [busy, setBusy] = useState(false);

  return (
    <Modal
      open={open}
      title="Con dấu, Hình mờ & Đầu/Chân trang"
      onClose={onClose}
      footer={
        <>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            disabled={busy || !text.trim()}
            onClick={async () => {
              setBusy(true);
              try {
                await onApply({
                  kind,
                  text: text.trim(),
                  color,
                  opacity,
                  pageNumbers: scope === "current" ? [currentPage] : undefined,
                  includePageNumber,
                });
                onClose();
              } finally {
                setBusy(false);
              }
            }}
          >
            Áp dụng vào PDF
          </Button>
        </>
      }
    >
      <div className="space-y-3 text-xs">
        <div className="grid grid-cols-4 gap-1.5">
          {(
            [
              ["stamp", "Con dấu"],
              ["watermark", "Hình mờ"],
              ["header", "Đầu trang"],
              ["footer", "Chân trang"],
            ] as const
          ).map(([id, lbl]) => (
            <button
              key={id}
              type="button"
              onClick={() => {
                setKind(id);
                if (id === "watermark") {
                  setOpacity(0.22);
                  setColor("#475569");
                  setText("LƯU HÀNH NỘI BỘ");
                } else if (id === "stamp") {
                  setOpacity(0.85);
                  setColor("#DC2626");
                  setText("ĐÃ DUYỆT");
                } else {
                  setOpacity(0.85);
                  setColor("#334155");
                  setText("VN-Office");
                }
              }}
              className={`py-1.5 rounded-md border font-medium ${
                kind === id
                  ? "bg-blue-50 border-blue-500 text-blue-700"
                  : "bg-white border-slate-200 text-slate-600"
              }`}
            >
              {lbl}
            </button>
          ))}
        </div>

        {kind === "stamp" && (
          <div className="flex flex-wrap gap-1.5">
            {STAMP_PRESETS.map((p) => (
              <button
                key={p}
                type="button"
                onClick={() => setText(p)}
                className="px-2 py-1 rounded border border-red-200 bg-red-50 text-red-700 text-[10.5px] font-bold"
              >
                {p}
              </button>
            ))}
          </div>
        )}

        <div>
          <label className="block text-[11px] font-medium text-workspace-muted mb-1">
            Nội dung (hỗ trợ đầy đủ dấu tiếng Việt)
          </label>
          <input
            type="text"
            value={text}
            onChange={(e) => setText(e.target.value)}
            className="w-full h-8 px-2.5 rounded-md border border-workspace-border text-xs"
          />
        </div>

        <div className="grid grid-cols-2 gap-3">
          <div>
            <label className="block text-[11px] font-medium text-workspace-muted mb-1">
              Màu chữ
            </label>
            <input
              type="color"
              value={color}
              onChange={(e) => setColor(e.target.value)}
              className="w-full h-8 rounded border border-workspace-border cursor-pointer"
            />
          </div>
          <div>
            <label className="block text-[11px] font-medium text-workspace-muted mb-1">
              Độ mờ ({Math.round(opacity * 100)}%)
            </label>
            <input
              type="range"
              min={0.1}
              max={1}
              step={0.05}
              value={opacity}
              onChange={(e) => setOpacity(Number(e.target.value))}
              className="w-full mt-2 accent-workspace-primary"
            />
          </div>
        </div>

        <div className="flex items-center justify-between gap-2 text-[11px]">
          <label className="flex items-center gap-1.5 cursor-pointer">
            <input
              type="radio"
              checked={scope === "all"}
              onChange={() => setScope("all")}
            />
            Tất cả {totalPages} trang
          </label>
          <label className="flex items-center gap-1.5 cursor-pointer">
            <input
              type="radio"
              checked={scope === "current"}
              onChange={() => setScope("current")}
            />
            Chỉ trang {currentPage}
          </label>
        </div>

        {(kind === "header" || kind === "footer") && (
          <label className="flex items-center gap-2 cursor-pointer text-[11px]">
            <input
              type="checkbox"
              checked={includePageNumber}
              onChange={(e) => setIncludePageNumber(e.target.checked)}
            />
            Kèm số trang (1/{totalPages})
          </label>
        )}
      </div>
    </Modal>
  );
}

// ================= Bates Numbering Dialog =================

interface BatesDialogProps {
  open: boolean;
  onClose: () => void;
  onApply: (opts: {
    prefix: string;
    startNumber: number;
    digits: number;
    suffix: string;
    corner: "top-left" | "top-right" | "bottom-left" | "bottom-right";
  }) => Promise<void>;
}

export function BatesDialog({ open, onClose, onApply }: BatesDialogProps) {
  const [prefix, setPrefix] = useState("HS-");
  const [startNumber, setStartNumber] = useState(1);
  const [digits, setDigits] = useState(6);
  const [suffix, setSuffix] = useState("");
  const [corner, setCorner] = useState<
    "top-left" | "top-right" | "bottom-left" | "bottom-right"
  >("bottom-right");

  const preview = `${prefix}${String(startNumber).padStart(digits, "0")}${suffix}`;

  return (
    <Modal
      open={open}
      title="Đánh số hồ sơ Bates"
      onClose={onClose}
      footer={
        <>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            onClick={async () => {
              await onApply({ prefix, startNumber, digits, suffix, corner });
              onClose();
            }}
          >
            Áp dụng đánh số
          </Button>
        </>
      }
    >
      <div className="space-y-3 text-xs">
        <div className="grid grid-cols-2 gap-3">
          <label className="block">
            <span className="text-[11px] text-workspace-muted">Tiền tố</span>
            <input
              type="text"
              value={prefix}
              onChange={(e) => setPrefix(e.target.value)}
              className="w-full h-8 px-2 rounded border border-workspace-border mt-1"
            />
          </label>
          <label className="block">
            <span className="text-[11px] text-workspace-muted">Hậu tố</span>
            <input
              type="text"
              value={suffix}
              onChange={(e) => setSuffix(e.target.value)}
              className="w-full h-8 px-2 rounded border border-workspace-border mt-1"
            />
          </label>
          <label className="block">
            <span className="text-[11px] text-workspace-muted">Số bắt đầu</span>
            <input
              type="number"
              min={1}
              value={startNumber}
              onChange={(e) => setStartNumber(Math.max(1, Number(e.target.value) || 1))}
              className="w-full h-8 px-2 rounded border border-workspace-border mt-1"
            />
          </label>
          <label className="block">
            <span className="text-[11px] text-workspace-muted">Số chữ số</span>
            <input
              type="number"
              min={1}
              max={10}
              value={digits}
              onChange={(e) => setDigits(Math.max(1, Math.min(10, Number(e.target.value) || 6)))}
              className="w-full h-8 px-2 rounded border border-workspace-border mt-1"
            />
          </label>
        </div>
        <label className="block">
          <span className="text-[11px] text-workspace-muted">Vị trí góc trang</span>
          <select
            value={corner}
            onChange={(e) =>
              setCorner(
                e.target.value as
                  | "top-left"
                  | "top-right"
                  | "bottom-left"
                  | "bottom-right"
              )
            }
            className="w-full h-8 px-2 rounded border border-workspace-border bg-white mt-1"
          >
            <option value="bottom-right">Dưới phải</option>
            <option value="bottom-left">Dưới trái</option>
            <option value="top-right">Trên phải</option>
            <option value="top-left">Trên trái</option>
          </select>
        </label>
        <div className="rounded bg-slate-50 border border-slate-200 px-3 py-2 text-center font-mono font-semibold text-slate-800">
          Xem trước: {preview}
        </div>
      </div>
    </Modal>
  );
}

// ================= Crop Pages Dialog =================

interface CropPagesDialogProps {
  open: boolean;
  onClose: () => void;
  onApply: (opts: {
    topMm: number;
    bottomMm: number;
    leftMm: number;
    rightMm: number;
  }) => Promise<void>;
}

export function CropPagesDialog({ open, onClose, onApply }: CropPagesDialogProps) {
  const [topMm, setTopMm] = useState(0);
  const [bottomMm, setBottomMm] = useState(0);
  const [leftMm, setLeftMm] = useState(0);
  const [rightMm, setRightMm] = useState(0);

  return (
    <Modal
      open={open}
      title="Cắt xén lề trang PDF (mm)"
      onClose={onClose}
      footer={
        <>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            onClick={async () => {
              await onApply({ topMm, bottomMm, leftMm, rightMm });
              onClose();
            }}
          >
            Cắt lề tất cả trang
          </Button>
        </>
      }
    >
      <div className="grid grid-cols-2 gap-3 text-xs">
        {[
          ["Trên (mm)", topMm, setTopMm],
          ["Dưới (mm)", bottomMm, setBottomMm],
          ["Trái (mm)", leftMm, setLeftMm],
          ["Phải (mm)", rightMm, setRightMm],
        ].map(([label, val, setter]) => (
          <label key={label as string} className="block">
            <span className="text-[11px] text-workspace-muted">{label as string}</span>
            <input
              type="number"
              min={0}
              max={100}
              value={val as number}
              onChange={(e) =>
                (setter as (n: number) => void)(Math.max(0, Number(e.target.value) || 0))
              }
              className="w-full h-8 px-2 rounded border border-workspace-border mt-1 tabular-nums"
            />
          </label>
        ))}
      </div>
    </Modal>
  );
}

// ================= Measure Scale Dialog =================

interface MeasureScaleDialogProps {
  open: boolean;
  scaleRatio: number;
  unit: PdfMeasureUnit;
  onClose: () => void;
  onApply: (scaleRatio: number, unit: PdfMeasureUnit) => void;
}

export function MeasureScaleDialog({
  open,
  scaleRatio,
  unit,
  onClose,
  onApply,
}: MeasureScaleDialogProps) {
  const [ratio, setRatio] = useState(scaleRatio);
  const [u, setU] = useState<PdfMeasureUnit>(unit);

  useEffect(() => {
    if (!open) return;
    setRatio(scaleRatio);
    setU(unit);
  }, [open, scaleRatio, unit]);

  return (
    <Modal
      open={open}
      title="Thiết lập tỉ lệ & đơn vị đo"
      onClose={onClose}
      footer={
        <>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            onClick={() => {
              onApply(Math.max(0.01, ratio), u);
              onClose();
            }}
          >
            Áp dụng
          </Button>
        </>
      }
    >
      <div className="grid grid-cols-2 gap-3 text-xs">
        <label className="block">
          <span className="text-[11px] text-workspace-muted">Hệ số tỉ lệ (VD: 1 = 1:1, 100 = 1:100)</span>
          <input
            type="number"
            step={0.1}
            min={0.01}
            value={ratio}
            onChange={(e) => setRatio(Number(e.target.value) || 1)}
            className="w-full h-8 px-2 rounded border border-workspace-border mt-1"
          />
        </label>
        <label className="block">
          <span className="text-[11px] text-workspace-muted">Đơn vị hiển thị</span>
          <select
            value={u}
            onChange={(e) => setU(e.target.value as PdfMeasureUnit)}
            className="w-full h-8 px-2 rounded border border-workspace-border bg-white mt-1"
          >
            <option value="mm">Milimét (mm)</option>
            <option value="cm">Centimét (cm)</option>
            <option value="m">Mét (m)</option>
            <option value="in">Inch (in)</option>
          </select>
        </label>
      </div>
    </Modal>
  );
}

// ================= PDF Properties & Sanitize Dialog =================

interface PdfPropertiesDialogProps {
  open: boolean;
  meta: PdfMetadataInfo | null;
  onClose: () => void;
  onSave: (meta: Partial<PdfMetadataInfo>, sanitize?: boolean) => Promise<void>;
}

export function PdfPropertiesDialog({
  open,
  meta,
  onClose,
  onSave,
}: PdfPropertiesDialogProps) {
  const [title, setTitle] = useState("");
  const [author, setAuthor] = useState("");
  const [subject, setSubject] = useState("");
  const [keywords, setKeywords] = useState("");

  useEffect(() => {
    if (!open || !meta) return;
    setTitle(meta.title);
    setAuthor(meta.author);
    setSubject(meta.subject);
    setKeywords(meta.keywords);
  }, [open, meta]);

  return (
    <Modal
      open={open}
      title="Thuộc tính & Siêu dữ liệu PDF"
      onClose={onClose}
      footer={
        <>
          <Button
            variant="ghost"
            size="sm"
            className="mr-auto text-status-danger"
            onClick={async () => {
              await onSave({}, true);
              onClose();
            }}
          >
            Xóa thông tin cá nhân
          </Button>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Đóng
          </Button>
          <Button
            variant="primary"
            size="sm"
            onClick={async () => {
              await onSave({ title, author, subject, keywords });
              onClose();
            }}
          >
            Lưu siêu dữ liệu
          </Button>
        </>
      }
    >
      <div className="space-y-2.5 text-xs">
        <div className="text-[11px] text-slate-500">
          Số trang: <strong>{meta?.pageCount ?? 0}</strong> · Tạo bởi:{" "}
          <strong>{meta?.creator || "—"}</strong>
        </div>
        {[
          ["Tiêu đề", title, setTitle],
          ["Tác giả", author, setAuthor],
          ["Chủ đề", subject, setSubject],
          ["Từ khóa (cách nhau dấu phẩy)", keywords, setKeywords],
        ].map(([label, val, setter]) => (
          <label key={label as string} className="block">
            <span className="text-[11px] text-workspace-muted">{label as string}</span>
            <input
              type="text"
              value={val as string}
              onChange={(e) => (setter as (s: string) => void)(e.target.value)}
              className="w-full h-8 px-2.5 rounded border border-workspace-border mt-1"
            />
          </label>
        ))}
      </div>
    </Modal>
  );
}

// ================= PDF Convert Dialog (PDF -> DOCX / XLSX) =================

export interface PdfConvertDialogSubmitOpts {
  rangeExpr: string;
  mergeSheets: boolean;
  enableOcr: boolean;
  forceOcr: boolean;
  ocrLang: PdfOcrLang;
  ocrEngine: PdfOcrEngineChoice;
  enablePostProcess: boolean;
  enableAiPolish: boolean;
  embedScanImageFallback: boolean;
  openAfterConvert: boolean;
}

interface PdfConvertDialogProps {
  open: boolean;
  target: "docx" | "xlsx";
  totalPages: number;
  progress?: PdfConvertProgress | null;
  onClose: () => void;
  onConvert: (opts: PdfConvertDialogSubmitOpts) => Promise<boolean>;
}

export function PdfConvertDialog({
  open,
  target,
  totalPages,
  progress,
  onClose,
  onConvert,
}: PdfConvertDialogProps) {
  const [rangeExpr, setRangeExpr] = useState("");
  const [mergeSheets, setMergeSheets] = useState(false);
  const [enableOcr, setEnableOcr] = useState(true);
  const [forceOcr, setForceOcr] = useState(false);
  const [ocrLang, setOcrLang] = useState<PdfOcrLang>("vie+eng");
  const [ocrEngine, setOcrEngine] = useState<PdfOcrEngineChoice>("auto");
  const [enablePostProcess, setEnablePostProcess] = useState(true);
  const [embedScanImageFallback, setEmbedScanImageFallback] = useState(true);
  const [openAfterConvert, setOpenAfterConvert] = useState(true);
  const [busy, setBusy] = useState(false);

  const title =
    target === "docx"
      ? "Chuyển đổi PDF → Word (.docx)"
      : "Chuyển đổi PDF → Excel (.xlsx)";

  return (
    <Modal
      open={open}
      title={title}
      description="Tự động nhận diện chữ tiếng Việt và bảng biểu khi chuyển đổi."
      onClose={() => {
        if (!busy) onClose();
      }}
      footer={
        <>
          <Button variant="secondary" size="sm" disabled={busy} onClick={onClose}>
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            disabled={busy}
            onClick={async () => {
              setBusy(true);
              try {
                const closeAfter = await onConvert({
                  rangeExpr,
                  mergeSheets,
                  enableOcr,
                  forceOcr,
                  ocrLang,
                  ocrEngine,
                  enablePostProcess,
                  enableAiPolish: false,
                  embedScanImageFallback,
                  openAfterConvert,
                });
                if (closeAfter) onClose();
              } finally {
                setBusy(false);
              }
            }}
          >
            {busy ? "Đang chuyển đổi..." : `Xuất tệp .${target}`}
          </Button>
        </>
      }
    >
      <div className="space-y-3 text-xs">
        <label className="block">
          <span className="text-[11px] text-workspace-muted">
            Khoảng trang (để trống = tất cả {totalPages} trang, ví dụ: 1-3, 5)
          </span>
          <input
            type="text"
            disabled={busy}
            value={rangeExpr}
            onChange={(e) => setRangeExpr(e.target.value)}
            placeholder={`1-${totalPages}`}
            className="w-full h-8 px-2.5 rounded border border-workspace-border mt-1 disabled:opacity-60"
          />
        </label>

        <div className="rounded-lg border border-slate-200 bg-slate-50/70 p-2.5 space-y-2">
          <label className="flex items-center gap-2 cursor-pointer font-medium text-workspace-ink">
            <input
              type="checkbox"
              disabled={busy}
              checked={enableOcr}
              onChange={(e) => {
                setEnableOcr(e.target.checked);
                if (!e.target.checked) setForceOcr(false);
              }}
            />
            Tự động nhận diện chữ (OCR) cho trang scan/ảnh
          </label>

          {enableOcr && (
            <div className="pl-5 space-y-2">
              <label className="flex items-center justify-between gap-3">
                <span className="text-[11px] text-workspace-muted">
                  Chế độ nhận diện
                </span>
                <select
                  disabled={busy}
                  value={ocrEngine}
                  onChange={(e) =>
                    setOcrEngine(e.target.value as PdfOcrEngineChoice)
                  }
                  className="h-7 px-2 rounded border border-workspace-border bg-white text-xs"
                >
                  <option value="auto">Nâng cao (Chính xác nhất)</option>
                  <option value="tesseract">Tiêu chuẩn (Nhanh)</option>
                </select>
              </label>
              {ocrEngine === "tesseract" && (
                <label className="flex items-center justify-between gap-3">
                  <span className="text-[11px] text-workspace-muted">
                    Ngôn ngữ nhận diện
                  </span>
                  <select
                    disabled={busy}
                    value={ocrLang}
                    onChange={(e) => setOcrLang(e.target.value as PdfOcrLang)}
                    className="h-7 px-2 rounded border border-workspace-border bg-white text-xs"
                  >
                    <option value="vie+eng">Tiếng Việt + Anh (Khuyên dùng)</option>
                    <option value="vie">Chỉ Tiếng Việt</option>
                    <option value="eng">Chỉ Tiếng Anh</option>
                  </select>
                </label>
              )}
              <label className="flex items-center gap-2 cursor-pointer text-[11px] text-slate-600">
                <input
                  type="checkbox"
                  disabled={busy}
                  checked={enablePostProcess}
                  onChange={(e) => setEnablePostProcess(e.target.checked)}
                />
                Chuẩn hóa dấu &amp; sửa lỗi chính tả tiếng Việt
              </label>
              <label className="flex items-center gap-2 cursor-pointer text-[11px] text-slate-600">
                <input
                  type="checkbox"
                  disabled={busy}
                  checked={forceOcr}
                  onChange={(e) => setForceOcr(e.target.checked)}
                />
                Ép chạy lại OCR cho cả trang đã có lớp chữ (khi font gốc bị lỗi)
              </label>
            </div>
          )}
        </div>

        {target === "docx" && (
          <div className="space-y-1.5">
            <label className="flex items-center gap-2 cursor-pointer">
              <input
                type="checkbox"
                disabled={busy}
                checked={embedScanImageFallback}
                onChange={(e) => setEmbedScanImageFallback(e.target.checked)}
              />
              Nhúng ảnh trang vào Word nếu OCR không đọc được chữ
            </label>
            <label className="flex items-center gap-2 cursor-pointer">
              <input
                type="checkbox"
                disabled={busy}
                checked={openAfterConvert}
                onChange={(e) => setOpenAfterConvert(e.target.checked)}
              />
              Mở tệp Word ngay trong VN-Office sau khi chuyển đổi
            </label>
          </div>
        )}

        {target === "xlsx" && (
          <label className="flex items-center gap-2 cursor-pointer">
            <input
              type="checkbox"
              disabled={busy}
              checked={mergeSheets}
              onChange={(e) => setMergeSheets(e.target.checked)}
            />
            Gộp tất cả trang vào 1 sheet duy nhất
          </label>
        )}

        {busy && progress && (
          <div className="rounded-lg border border-blue-200 bg-blue-50/70 p-2.5 space-y-1.5">
            <div className="flex items-center justify-between text-[11px] font-medium text-blue-800">
              <span className="truncate pr-2">{progress.stage}</span>
              <span className="tabular-nums shrink-0">{progress.percent}%</span>
            </div>
            <div className="w-full h-2 rounded-full bg-blue-100 overflow-hidden">
              <div
                className="h-full bg-workspace-primary transition-all duration-150"
                style={{ width: `${Math.max(4, Math.min(100, progress.percent))}%` }}
              />
            </div>
          </div>
        )}
      </div>
    </Modal>
  );
}
