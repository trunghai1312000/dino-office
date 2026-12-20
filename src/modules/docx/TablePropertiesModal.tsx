import { useEffect, useState } from "react";
import type { Editor } from "@tiptap/react";
import { Check } from "lucide-react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";
import type { CellBorderPreset } from "@/modules/docx/types";

interface TablePropertiesModalProps {
  open: boolean;
  editor: Editor | null;
  onClose: () => void;
}

export function TablePropertiesModal({
  open,
  editor,
  onClose,
}: TablePropertiesModalProps) {
  const [tableWidthPct, setTableWidthPct] = useState(100);
  const [cellPaddingPx, setCellPaddingPx] = useState(6);
  const [borderPreset, setBorderPreset] = useState<CellBorderPreset>("all");
  const [borderColor, setBorderColor] = useState("#64748B");
  const [borderWidthPx, setBorderWidthPx] = useState(1);
  const [cellBg, setCellBg] = useState("");
  const [repeatHeaderRow, setRepeatHeaderRow] = useState(false);

  useEffect(() => {
    if (!open || !editor) return;
    const tAttrs = editor.getAttributes("table");
    setTableWidthPct(Number(tAttrs.tableWidthPct) || 100);
    setCellPaddingPx(Number(tAttrs.cellPaddingPx) || 6);
    setBorderPreset(tAttrs.dataLayout ? "none" : "all");
    setRepeatHeaderRow(Boolean(tAttrs.repeatHeaderRow));
    setCellBg(
      (editor.getAttributes("tableCell").backgroundColor as string) || ""
    );
  }, [open, editor]);

  const handleApply = () => {
    if (!editor) return;
    const chain = editor.chain().focus();
    chain.setTableProperties({
      tableWidthPct: Math.max(25, Math.min(100, tableWidthPct)),
      cellPaddingPx: Math.max(0, Math.min(24, cellPaddingPx)),
      repeatHeaderRow,
      dataLayout: borderPreset === "none" ? "borderless" : null,
    });
    chain.applyTableBorderPreset(borderPreset, borderColor, borderWidthPx);
    if (cellBg) chain.setCellBackground(cellBg);
    chain.run();
    onClose();
  };

  return (
    <Modal
      open={open}
      title="Thuộc tính bảng"
      description="Điều chỉnh độ rộng bảng, khoảng đệm ô, đường viền (tất cả / không viền / viền ngoài), màu nền và lặp lại tiêu đề."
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
      <div className="flex flex-col gap-3 text-xs">
        <div className="grid grid-cols-2 gap-2.5">
          <label className="flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Độ rộng bảng (%)</span>
            <input
              type="number"
              min={25}
              max={100}
              value={tableWidthPct}
              onChange={(e) => setTableWidthPct(Number(e.target.value) || 100)}
              className="h-8 px-2 rounded-lg border border-workspace-border tabular-nums"
            />
          </label>
          <label className="flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Đệm trong ô (px)</span>
            <input
              type="number"
              min={0}
              max={24}
              value={cellPaddingPx}
              onChange={(e) => setCellPaddingPx(Number(e.target.value) || 0)}
              className="h-8 px-2 rounded-lg border border-workspace-border tabular-nums"
            />
          </label>
        </div>

        <div className="grid grid-cols-3 gap-2">
          <label className="col-span-2 flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Kiểu đường viền</span>
            <select
              value={borderPreset}
              onChange={(e) => setBorderPreset(e.target.value as CellBorderPreset)}
              className="h-8 px-2 rounded-lg border border-workspace-border bg-white"
            >
              <option value="all">Tất cả viền</option>
              <option value="none">Không viền (No Border)</option>
              <option value="outer">Chỉ viền ngoài</option>
              <option value="horizontal">Chỉ kẻ ngang</option>
            </select>
          </label>
          <label className="flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Độ dày (px)</span>
            <input
              type="number"
              min={0.5}
              max={4}
              step={0.5}
              value={borderWidthPx}
              onChange={(e) => setBorderWidthPx(Number(e.target.value) || 1)}
              className="h-8 px-2 rounded-lg border border-workspace-border tabular-nums"
            />
          </label>
        </div>

        <div className="grid grid-cols-2 gap-2.5">
          <label className="flex items-center justify-between px-3 py-2 rounded-lg border border-workspace-border bg-slate-50/50">
            <span className="font-medium text-workspace-ink">Màu viền</span>
            <input
              type="color"
              value={borderColor}
              onChange={(e) => setBorderColor(e.target.value)}
              className="w-8 h-5 border-0 bg-transparent cursor-pointer"
            />
          </label>
          <label className="flex items-center justify-between px-3 py-2 rounded-lg border border-workspace-border bg-slate-50/50">
            <span className="font-medium text-workspace-ink">Màu nền ô</span>
            <div className="flex items-center gap-1.5">
              <input
                type="color"
                value={cellBg || "#F8FAFC"}
                onChange={(e) => setCellBg(e.target.value)}
                className="w-8 h-5 border-0 bg-transparent cursor-pointer"
              />
              {cellBg && (
                <button
                  type="button"
                  onClick={() => setCellBg("")}
                  className="text-[10px] text-slate-500 hover:text-status-danger"
                >
                  Xóa
                </button>
              )}
            </div>
          </label>
        </div>

        <label className="flex items-center gap-2 py-1 cursor-pointer">
          <input
            type="checkbox"
            checked={repeatHeaderRow}
            onChange={(e) => setRepeatHeaderRow(e.target.checked)}
            className="accent-workspace-primary"
          />
          <span className="text-workspace-ink">
            Lặp lại dòng tiêu đề khi bảng sang trang mới (Word `tblHeader`)
          </span>
        </label>
      </div>
    </Modal>
  );
}
