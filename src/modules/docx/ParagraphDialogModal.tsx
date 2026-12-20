import { useEffect, useState } from "react";
import type { Editor } from "@tiptap/react";
import { Check } from "lucide-react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";

interface ParagraphDialogModalProps {
  open: boolean;
  editor: Editor | null;
  onClose: () => void;
  onOpenTabsModal: () => void;
}

function ptToCm(raw?: string | null): string {
  if (!raw) return "0";
  const num = parseFloat(raw);
  if (!Number.isFinite(num)) return "0";
  const pt = raw.includes("px") ? num * 0.75 : num;
  return ((pt * 2.54) / 72).toFixed(2).replace(/\.00$/, "");
}

function cmToPtString(cmStr: string): string | null {
  const cm = parseFloat(cmStr.replace(",", "."));
  if (!Number.isFinite(cm) || Math.abs(cm) < 0.01) return null;
  const pt = Math.round(((cm * 72) / 2.54) * 10) / 10;
  return `${pt}pt`;
}

export function ParagraphDialogModal({
  open,
  editor,
  onClose,
  onOpenTabsModal,
}: ParagraphDialogModalProps) {
  const [align, setAlign] = useState<"left" | "center" | "right" | "justify">("left");
  const [leftCm, setLeftCm] = useState("0");
  const [rightCm, setRightCm] = useState("0");
  const [specialMode, setSpecialMode] = useState<"none" | "firstLine" | "hanging">("none");
  const [specialCm, setSpecialCm] = useState("1.27");
  const [spaceBeforePt, setSpaceBeforePt] = useState("0");
  const [spaceAfterPt, setSpaceAfterPt] = useState("6");
  const [lineHeight, setLineHeight] = useState("1.3");
  const [borderPreset, setBorderPreset] = useState<"none" | "bottom" | "box" | "left">("none");
  const [shading, setShading] = useState("");

  useEffect(() => {
    if (!open || !editor) return;
    const attrs = editor.state.selection.$from.parent.attrs;
    setAlign((attrs.textAlign as "left" | "center" | "right" | "justify") || "left");
    setLeftCm(ptToCm(attrs.marginLeft as string | null));
    setRightCm(ptToCm(attrs.marginRight as string | null));

    const indentRaw = (attrs.textIndent as string | null) ?? null;
    if (indentRaw && indentRaw.trim().startsWith("-")) {
      setSpecialMode("hanging");
      setSpecialCm(ptToCm(indentRaw.replace("-", "")));
    } else if (indentRaw) {
      setSpecialMode("firstLine");
      setSpecialCm(ptToCm(indentRaw));
    } else {
      setSpecialMode("none");
      setSpecialCm("1.27");
    }

    setSpaceBeforePt(String(parseFloat((attrs.spaceBefore as string) || "0") || 0));
    setSpaceAfterPt(String(parseFloat((attrs.spaceAfter as string) || "6") || 0));
    setLineHeight((attrs.lineHeight as string) || "1.3");
    setBorderPreset(
      (attrs.borderPreset as "none" | "bottom" | "box" | "left") || "none"
    );
    setShading((attrs.backgroundColor as string) || "");
  }, [open, editor]);

  const handleApply = () => {
    if (!editor) return;
    const nodeName = editor.state.selection.$from.parent.type.name;
    let textIndent: string | null = null;
    if (specialMode === "firstLine") {
      textIndent = cmToPtString(specialCm);
    } else if (specialMode === "hanging") {
      const posPt = cmToPtString(specialCm);
      textIndent = posPt ? `-${posPt}` : null;
    }

    const before = parseFloat(spaceBeforePt) || 0;
    const after = parseFloat(spaceAfterPt) || 0;

    editor
      .chain()
      .focus()
      .setTextAlign(align)
      .updateAttributes(nodeName, {
        marginLeft: cmToPtString(leftCm),
        marginRight: cmToPtString(rightCm),
        textIndent,
        spaceBefore: before > 0 ? `${before}pt` : null,
        spaceAfter: after > 0 ? `${after}pt` : null,
        lineHeight: lineHeight || null,
        borderPreset,
        backgroundColor: shading || null,
      })
      .run();
    onClose();
  };

  return (
    <Modal
      open={open}
      title="Đoạn văn chi tiết"
      description="Căn chỉnh thụt đầu dòng, thụt treo, khoảng cách Trước/Sau (pt), giãn dòng và viền."
      onClose={onClose}
      footer={
        <>
          <Button
            variant="secondary"
            size="sm"
            onClick={() => {
              onClose();
              onOpenTabsModal();
            }}
            className="mr-auto"
          >
            Điểm dừng Tab...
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
            <span className="font-medium text-workspace-muted">Căn lề</span>
            <select
              value={align}
              onChange={(e) => setAlign(e.target.value as typeof align)}
              className="h-8 px-2 rounded-lg border border-workspace-border bg-white"
            >
              <option value="left">Trái</option>
              <option value="center">Giữa</option>
              <option value="right">Phải</option>
              <option value="justify">Đều hai bên (Justify)</option>
            </select>
          </label>
          <label className="flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Giãn dòng</span>
            <input
              type="number"
              step="0.05"
              min={1}
              max={3}
              value={lineHeight}
              onChange={(e) => setLineHeight(e.target.value)}
              className="h-8 px-2 rounded-lg border border-workspace-border tabular-nums"
            />
          </label>
        </div>

        <div className="grid grid-cols-2 gap-2.5">
          <label className="flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Lề trái (cm)</span>
            <input
              type="number"
              step="0.1"
              min={0}
              max={8}
              value={leftCm}
              onChange={(e) => setLeftCm(e.target.value)}
              className="h-8 px-2 rounded-lg border border-workspace-border tabular-nums"
            />
          </label>
          <label className="flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Lề phải (cm)</span>
            <input
              type="number"
              step="0.1"
              min={0}
              max={8}
              value={rightCm}
              onChange={(e) => setRightCm(e.target.value)}
              className="h-8 px-2 rounded-lg border border-workspace-border tabular-nums"
            />
          </label>
        </div>

        <div className="grid grid-cols-2 gap-2.5">
          <label className="flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Thụt đặc biệt</span>
            <select
              value={specialMode}
              onChange={(e) => setSpecialMode(e.target.value as typeof specialMode)}
              className="h-8 px-2 rounded-lg border border-workspace-border bg-white"
            >
              <option value="none">Không</option>
              <option value="firstLine">Thụt dòng đầu</option>
              <option value="hanging">Thụt treo (Hanging)</option>
            </select>
          </label>
          <label className="flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Mức thụt (cm)</span>
            <input
              type="number"
              step="0.1"
              min={0}
              max={5}
              disabled={specialMode === "none"}
              value={specialCm}
              onChange={(e) => setSpecialCm(e.target.value)}
              className="h-8 px-2 rounded-lg border border-workspace-border tabular-nums disabled:opacity-40"
            />
          </label>
        </div>

        <div className="grid grid-cols-2 gap-2.5">
          <label className="flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Cách trước (pt)</span>
            <input
              type="number"
              min={0}
              max={72}
              value={spaceBeforePt}
              onChange={(e) => setSpaceBeforePt(e.target.value)}
              className="h-8 px-2 rounded-lg border border-workspace-border tabular-nums"
            />
          </label>
          <label className="flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Cách sau (pt)</span>
            <input
              type="number"
              min={0}
              max={72}
              value={spaceAfterPt}
              onChange={(e) => setSpaceAfterPt(e.target.value)}
              className="h-8 px-2 rounded-lg border border-workspace-border tabular-nums"
            />
          </label>
        </div>

        <div className="grid grid-cols-2 gap-2.5">
          <label className="flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Đường viền đoạn</span>
            <select
              value={borderPreset}
              onChange={(e) => setBorderPreset(e.target.value as typeof borderPreset)}
              className="h-8 px-2 rounded-lg border border-workspace-border bg-white"
            >
              <option value="none">Không viền</option>
              <option value="bottom">Gạch chân dưới</option>
              <option value="box">Khung bao quanh</option>
              <option value="left">Vạch dọc bên trái</option>
            </select>
          </label>
          <label className="flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Màu nền đoạn</span>
            <div className="flex items-center gap-2 h-8 px-2 rounded-lg border border-workspace-border">
              <input
                type="color"
                value={shading || "#F1F5F9"}
                onChange={(e) => setShading(e.target.value)}
                className="w-7 h-5 border-0 bg-transparent cursor-pointer"
              />
              {shading && (
                <button
                  type="button"
                  onClick={() => setShading("")}
                  className="text-[11px] text-slate-500 hover:text-status-danger ml-auto"
                >
                  Xóa nền
                </button>
              )}
            </div>
          </label>
        </div>
      </div>
    </Modal>
  );
}
