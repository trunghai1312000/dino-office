import { useEffect, useState } from "react";
import type { Editor } from "@tiptap/react";
import { Check } from "lucide-react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";

interface FontDialogModalProps {
  open: boolean;
  editor: Editor | null;
  onClose: () => void;
}

const FONTS = [
  "Times New Roman",
  "Be Vietnam Pro",
  "Arial",
  "Calibri",
  "Georgia",
];

export function FontDialogModal({ open, editor, onClose }: FontDialogModalProps) {
  const [fontFamily, setFontFamily] = useState("Times New Roman");
  const [fontSize, setFontSize] = useState("13");
  const [bold, setBold] = useState(false);
  const [italic, setItalic] = useState(false);
  const [underline, setUnderline] = useState(false);
  const [strike, setStrike] = useState(false);
  const [color, setColor] = useState("#0F172A");
  const [highlight, setHighlight] = useState("");

  useEffect(() => {
    if (!open || !editor) return;
    const ts = editor.getAttributes("textStyle");
    setFontFamily((ts.fontFamily as string) || "Times New Roman");
    setFontSize(((ts.fontSize as string) || "13pt").replace("pt", ""));
    setBold(editor.isActive("bold"));
    setItalic(editor.isActive("italic"));
    setUnderline(editor.isActive("underline"));
    setStrike(editor.isActive("strike"));
    setColor((ts.color as string) || "#0F172A");
    setHighlight(
      (editor.getAttributes("textHighlight").color as string) || ""
    );
  }, [open, editor]);

  const handleApply = () => {
    if (!editor) return;
    const sizeNum = Math.max(8, Math.min(72, parseFloat(fontSize) || 13));
    const chain = editor.chain().focus();
    chain.setFontFamily(fontFamily).setFontSize(`${sizeNum}pt`).setColor(color);
    if (highlight) chain.setHighlight(highlight);
    else chain.unsetHighlight();

    if (bold !== editor.isActive("bold")) chain.toggleBold();
    if (italic !== editor.isActive("italic")) chain.toggleItalic();
    if (underline !== editor.isActive("underline")) chain.toggleUnderline();
    if (strike !== editor.isActive("strike")) chain.toggleStrike();
    chain.run();
    onClose();
  };

  return (
    <Modal
      open={open}
      title="Phông chữ chi tiết"
      description="Tùy chỉnh kiểu chữ, cỡ chữ lẻ (ví dụ 13.5 pt), màu sắc và hiệu ứng."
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
            onClick={handleApply}
          >
            Áp dụng
          </Button>
        </>
      }
    >
      <div className="flex flex-col gap-3.5 text-xs">
        <div className="grid grid-cols-3 gap-2.5">
          <label className="col-span-2 flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Phông chữ</span>
            <select
              value={fontFamily}
              onChange={(e) => setFontFamily(e.target.value)}
              className="h-9 px-2.5 rounded-lg border border-workspace-border bg-white text-xs text-workspace-ink"
            >
              {FONTS.map((f) => (
                <option key={f} value={f}>
                  {f}
                </option>
              ))}
            </select>
          </label>
          <label className="flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Cỡ chữ (pt)</span>
            <input
              type="number"
              step="0.5"
              min={8}
              max={72}
              value={fontSize}
              onChange={(e) => setFontSize(e.target.value)}
              className="h-9 px-2.5 rounded-lg border border-workspace-border bg-white text-xs tabular-nums text-workspace-ink"
            />
          </label>
        </div>

        <div className="grid grid-cols-2 gap-2.5">
          <label className="flex items-center justify-between gap-2 px-3 py-2 rounded-lg border border-workspace-border bg-slate-50/50">
            <span className="font-medium text-workspace-ink">Màu chữ</span>
            <input
              type="color"
              value={color}
              onChange={(e) => setColor(e.target.value)}
              className="w-8 h-6 cursor-pointer border-0 bg-transparent"
            />
          </label>
          <label className="flex items-center justify-between gap-2 px-3 py-2 rounded-lg border border-workspace-border bg-slate-50/50">
            <span className="font-medium text-workspace-ink">Tô nền</span>
            <div className="flex items-center gap-1.5">
              <input
                type="color"
                value={highlight || "#FEF08A"}
                onChange={(e) => setHighlight(e.target.value)}
                className="w-8 h-6 cursor-pointer border-0 bg-transparent"
              />
              {highlight && (
                <button
                  type="button"
                  onClick={() => setHighlight("")}
                  className="text-[10px] text-slate-500 hover:text-status-danger"
                >
                  Xóa
                </button>
              )}
            </div>
          </label>
        </div>

        <div className="flex flex-wrap gap-2">
          {(
            [
              ["Đậm", bold, setBold],
              ["Nghiêng", italic, setItalic],
              ["Gạch chân", underline, setUnderline],
              ["Gạch ngang", strike, setStrike],
            ] as const
          ).map(([label, checked, setter]) => (
            <label
              key={label}
              className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg border border-workspace-border cursor-pointer hover:bg-slate-50"
            >
              <input
                type="checkbox"
                checked={checked}
                onChange={(e) => setter(e.target.checked)}
                className="accent-workspace-primary"
              />
              <span>{label}</span>
            </label>
          ))}
        </div>

        <div className="rounded-lg border border-dashed border-slate-300 bg-white p-4 text-center min-h-[64px] flex items-center justify-center">
          <span
            style={{
              fontFamily,
              fontSize: `${Math.min(28, Math.max(9, parseFloat(fontSize) || 13))}pt`,
              fontWeight: bold ? 700 : 400,
              fontStyle: italic ? "italic" : "normal",
              textDecoration: [
                underline ? "underline" : "",
                strike ? "line-through" : "",
              ]
                .filter(Boolean)
                .join(" "),
              color,
              backgroundColor: highlight || "transparent",
              padding: highlight ? "0 4px" : undefined,
            }}
          >
            Cộng hòa Xã hội Chủ nghĩa Việt Nam
          </span>
        </div>
      </div>
    </Modal>
  );
}
