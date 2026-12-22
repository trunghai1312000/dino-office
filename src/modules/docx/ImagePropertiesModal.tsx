import { useEffect, useState } from "react";
import type { Editor } from "@tiptap/react";
import { Check, ImagePlus } from "lucide-react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";
import { CM_TO_PX } from "@/modules/docx/types";
import { buildErrorMessage, pickSignatureImage } from "@/services/fileService";
import { useAppStore } from "@/store/useAppStore";

interface ImagePropertiesModalProps {
  open: boolean;
  editor: Editor | null;
  onClose: () => void;
}

function uint8ToBase64(bytes: Uint8Array): string {
  let binary = "";
  for (let i = 0; i < bytes.length; i += 8192) {
    binary += String.fromCharCode(...bytes.subarray(i, i + 8192));
  }
  return btoa(binary);
}

export function ImagePropertiesModal({
  open,
  editor,
  onClose,
}: ImagePropertiesModalProps) {
  const addToast = useAppStore((s) => s.addToast);
  const [widthCm, setWidthCm] = useState("8");
  const [origSize, setOrigSize] = useState<{ w: number; h: number } | null>(null);
  const [align, setAlign] = useState<"left" | "center" | "right">("center");
  const [caption, setCaption] = useState("");

  useEffect(() => {
    if (!open || !editor) return;
    const attrs = editor.getAttributes("image");
    const wPx = Number(attrs.widthPx) || 280;
    const hPx = Number(attrs.heightPx) || 0;
    setOrigSize(hPx > 0 ? { w: wPx, h: hPx } : null);
    setWidthCm((wPx / CM_TO_PX).toFixed(1));
    setAlign((attrs.align as "left" | "center" | "right") || "center");
    setCaption((attrs.caption as string) || "");
  }, [open, editor]);

  const handleApply = () => {
    if (!editor) return;
    const cm = Math.max(1, Math.min(18, parseFloat(widthCm) || 8));
    const widthPx = Math.round(cm * CM_TO_PX);
    const heightPx =
      origSize && origSize.w > 0 && origSize.h > 0
        ? Math.round((widthPx / origSize.w) * origSize.h)
        : null;
    editor
      .chain()
      .focus()
      .updateAttributes("image", {
        widthPx,
        heightPx,
        align,
        caption: caption.trim(),
        alt: caption.trim() || "Ảnh trong tài liệu",
      })
      .run();
    onClose();
  };

  const handleReplace = async () => {
    if (!editor) return;
    try {
      const selected = await pickSignatureImage();
      if (!selected) return;
      const base64 = uint8ToBase64(selected.bytes);
      editor
        .chain()
        .focus()
        .updateAttributes("image", {
          src: `data:${selected.mimeType};base64,${base64}`,
          alt: selected.name,
        })
        .run();
    } catch (error) {
      addToast("danger", "Không thể đổi ảnh", buildErrorMessage(error, ""));
    }
  };

  return (
    <Modal
      open={open}
      title="Thuộc tính hình ảnh"
      description="Chỉnh kích thước theo cm (tự giữ tỷ lệ), căn lề và chú thích ảnh."
      onClose={onClose}
      footer={
        <>
          <Button
            variant="secondary"
            size="sm"
            icon={<ImagePlus className="w-3.5 h-3.5" />}
            onClick={() => void handleReplace()}
            className="mr-auto"
          >
            Đổi ảnh khác
          </Button>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            icon={<Check className="w-3.5 h-3.5" />}
            onClick={handleApply}
          >
            Áp dụng
          </Button>
        </>
      }
    >
      <div className="flex flex-col gap-3 text-xs">
        <div className="grid grid-cols-2 gap-2.5">
          <label className="flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Chiều rộng (cm)</span>
            <input
              type="number"
              step="0.5"
              min={1}
              max={18}
              value={widthCm}
              onChange={(e) => setWidthCm(e.target.value)}
              className="h-8 px-2 rounded-lg border border-workspace-border tabular-nums"
            />
          </label>
          <label className="flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Căn lề ảnh</span>
            <select
              value={align}
              onChange={(e) => setAlign(e.target.value as typeof align)}
              className="h-8 px-2 rounded-lg border border-workspace-border bg-white"
            >
              <option value="left">Trái</option>
              <option value="center">Giữa</option>
              <option value="right">Phải</option>
            </select>
          </label>
        </div>

        <label className="flex flex-col gap-1">
          <span className="font-medium text-workspace-muted">Chú thích (Caption / Alt text)</span>
          <input
            type="text"
            value={caption}
            onChange={(e) => setCaption(e.target.value)}
            placeholder="Ví dụ: Hình 1. Sơ đồ quy trình..."
            className="h-8 px-2.5 rounded-lg border border-workspace-border"
          />
        </label>
      </div>
    </Modal>
  );
}
