import { useEffect, useRef, useState } from "react";
import { Eraser, PenTool, Type, Upload } from "lucide-react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";
import type { SignatureDraft } from "@/modules/pdf/PdfSignatureOverlay";
import { pickSignatureImage } from "@/services/fileService";

interface SignatureDialogProps {
  open: boolean;
  onClose: () => void;
  onConfirm: (draft: SignatureDraft) => void;
}

type SignTab = "draw" | "type" | "upload";

const INK_COLORS = [
  { hex: "#0F172A", label: "Đen" },
  { hex: "#1D4ED8", label: "Xanh bút bi" },
  { hex: "#DC2626", label: "Đỏ" },
];

const SIGN_FONTS = [
  { id: "serif", label: "Cổ điển nghiêng", css: 'italic 700 44px "Georgia", serif' },
  { id: "script", label: "Bút máy mềm", css: 'italic 600 46px "Brush Script MT", "Segoe Script", cursive' },
  { id: "sans", label: "Hiện đại rõ nét", css: '600 38px "Be Vietnam Pro", Arial, sans-serif' },
];

export function SignatureDialog({
  open,
  onClose,
  onConfirm,
}: SignatureDialogProps) {
  const [tab, setTab] = useState<SignTab>("draw");
  const [inkColor, setInkColor] = useState("#1D4ED8");
  const [typedText, setTypedText] = useState("Nguyễn Văn A");
  const [fontIdx, setFontIdx] = useState(0);
  const [hasDrawn, setHasDrawn] = useState(false);

  const canvasRef = useRef<HTMLCanvasElement | null>(null);
  const drawingRef = useRef(false);

  useEffect(() => {
    if (open && tab === "draw") {
      clearCanvas();
    }
  }, [open, tab]);

  const clearCanvas = () => {
    const c = canvasRef.current;
    if (!c) return;
    const ctx = c.getContext("2d");
    if (!ctx) return;
    ctx.clearRect(0, 0, c.width, c.height);
    setHasDrawn(false);
  };

  const getPt = (e: React.PointerEvent<HTMLCanvasElement>) => {
    const c = canvasRef.current!;
    const r = c.getBoundingClientRect();
    return {
      x: ((e.clientX - r.left) / r.width) * c.width,
      y: ((e.clientY - r.top) / r.height) * c.height,
    };
  };

  const handleDown = (e: React.PointerEvent<HTMLCanvasElement>) => {
    const ctx = canvasRef.current?.getContext("2d");
    if (!ctx) return;
    drawingRef.current = true;
    e.currentTarget.setPointerCapture(e.pointerId);
    const p = getPt(e);
    ctx.strokeStyle = inkColor;
    ctx.lineWidth = 3;
    ctx.lineCap = "round";
    ctx.lineJoin = "round";
    ctx.beginPath();
    ctx.moveTo(p.x, p.y);
  };

  const handleMove = (e: React.PointerEvent<HTMLCanvasElement>) => {
    if (!drawingRef.current) return;
    const ctx = canvasRef.current?.getContext("2d");
    if (!ctx) return;
    const p = getPt(e);
    ctx.lineTo(p.x, p.y);
    ctx.stroke();
    setHasDrawn(true);
  };

  const handleUp = () => {
    drawingRef.current = false;
  };

  const canvasToDraft = async (canvas: HTMLCanvasElement, name: string) => {
    const blob = await new Promise<Blob | null>((resolve) =>
      canvas.toBlob(resolve, "image/png")
    );
    if (!blob) return;
    const bytes = new Uint8Array(await blob.arrayBuffer());
    const objectUrl = URL.createObjectURL(blob);
    onConfirm({
      name,
      bytes,
      mimeType: "image/png",
      objectUrl,
      naturalWidth: canvas.width,
      naturalHeight: canvas.height,
    });
    onClose();
  };

  const handleConfirm = async () => {
    if (tab === "draw") {
      if (!canvasRef.current || !hasDrawn) return;
      await canvasToDraft(canvasRef.current, "chu-ky-ve-tay.png");
      return;
    }
    if (tab === "type") {
      const text = typedText.trim();
      if (!text) return;
      const off = document.createElement("canvas");
      off.width = 480;
      off.height = 140;
      const ctx = off.getContext("2d");
      if (!ctx) return;
      ctx.font = SIGN_FONTS[fontIdx]!.css;
      ctx.fillStyle = inkColor;
      ctx.textAlign = "center";
      ctx.textBaseline = "middle";
      ctx.fillText(text, off.width / 2, off.height / 2);
      await canvasToDraft(off, "chu-ky-go.png");
      return;
    }
    const picked = await pickSignatureImage();
    if (!picked) return;
    const ab = picked.bytes.buffer.slice(
      picked.bytes.byteOffset,
      picked.bytes.byteOffset + picked.bytes.byteLength
    ) as ArrayBuffer;
    const objectUrl = URL.createObjectURL(new Blob([ab], { type: picked.mimeType }));
    const img = new Image();
    img.onload = () => {
      onConfirm({
        name: picked.name,
        bytes: picked.bytes,
        mimeType: picked.mimeType,
        objectUrl,
        naturalWidth: img.naturalWidth || 400,
        naturalHeight: img.naturalHeight || 160,
      });
      onClose();
    };
    img.src = objectUrl;
  };

  return (
    <Modal
      open={open}
      title="Tạo & Chèn chữ ký"
      onClose={onClose}
      footer={
        <>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            disabled={
              (tab === "draw" && !hasDrawn) ||
              (tab === "type" && !typedText.trim())
            }
            onClick={() => void handleConfirm()}
          >
            {tab === "upload" ? "Chọn tệp ảnh..." : "Dùng chữ ký này"}
          </Button>
        </>
      }
    >
      <div className="space-y-3 text-xs">
        <div className="flex border-b border-slate-200">
          {(
            [
              { id: "draw", label: "Vẽ tay", icon: PenTool },
              { id: "type", label: "Gõ chữ ký", icon: Type },
              { id: "upload", label: "Tải ảnh PNG/JPG", icon: Upload },
            ] as const
          ).map(({ id, label, icon: Icon }) => (
            <button
              key={id}
              type="button"
              onClick={() => setTab(id)}
              className={`px-3 py-2 text-xs font-medium border-b-2 inline-flex items-center gap-1.5 ${
                tab === id
                  ? "border-workspace-primary text-workspace-primary"
                  : "border-transparent text-slate-500 hover:text-slate-800"
              }`}
            >
              <Icon className="w-3.5 h-3.5" />
              {label}
            </button>
          ))}
        </div>

        {(tab === "draw" || tab === "type") && (
          <div className="flex items-center justify-between gap-2">
            <div className="flex items-center gap-1.5">
              <span className="text-[11px] text-slate-500">Màu mực:</span>
              {INK_COLORS.map((c) => (
                <button
                  key={c.hex}
                  type="button"
                  title={c.label}
                  onClick={() => setInkColor(c.hex)}
                  style={{ backgroundColor: c.hex }}
                  className={`w-5 h-5 rounded-full border ${
                    inkColor === c.hex ? "ring-2 ring-blue-500 border-white" : "border-slate-300"
                  }`}
                />
              ))}
            </div>
            {tab === "draw" && (
              <button
                type="button"
                onClick={clearCanvas}
                className="text-[11px] text-slate-600 hover:text-status-danger inline-flex items-center gap-1"
              >
                <Eraser className="w-3 h-3" /> Xóa vẽ lại
              </button>
            )}
          </div>
        )}

        {tab === "draw" && (
          <canvas
            ref={canvasRef}
            width={440}
            height={160}
            onPointerDown={handleDown}
            onPointerMove={handleMove}
            onPointerUp={handleUp}
            onPointerLeave={handleUp}
            className="w-full h-40 rounded-lg border-2 border-dashed border-slate-300 bg-slate-50 cursor-crosshair touch-none"
          />
        )}

        {tab === "type" && (
          <div className="space-y-2.5">
            <input
              type="text"
              value={typedText}
              onChange={(e) => setTypedText(e.target.value)}
              placeholder="Nhập họ tên chữ ký..."
              className="w-full h-9 px-3 rounded-lg border border-workspace-border text-sm"
            />
            <div className="grid grid-cols-1 gap-1.5">
              {SIGN_FONTS.map((f, i) => (
                <button
                  key={f.id}
                  type="button"
                  onClick={() => setFontIdx(i)}
                  className={`px-3 py-2 rounded-lg border text-center ${
                    fontIdx === i
                      ? "border-blue-500 bg-blue-50"
                      : "border-slate-200 bg-white hover:bg-slate-50"
                  }`}
                >
                  <span style={{ font: f.css, fontSize: 24, color: inkColor }}>
                    {typedText || "Chữ ký"}
                  </span>
                </button>
              ))}
            </div>
          </div>
        )}

        {tab === "upload" && (
          <div className="rounded-lg border border-dashed border-slate-300 bg-slate-50 py-8 text-center text-slate-600">
            Bấm <strong>&quot;Chọn tệp ảnh...&quot;</strong> để chọn ảnh chữ ký nền trong suốt (.png / .jpg) trên máy tính.
          </div>
        )}
      </div>
    </Modal>
  );
}
