import { useEffect, useState } from "react";
import type { Editor } from "@tiptap/react";
import { Check } from "lucide-react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";
import { CM_TO_PX, type CellBorderPreset } from "@/modules/docx/types";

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
  const [widthUnit, setWidthUnit] = useState<"%" | "cm">("%");
  const [tableWidthVal, setTableWidthVal] = useState("100");
  const [tableIndentCm, setTableIndentCm] = useState("0");
  const [tableAlign, setTableAlign] = useState<"left" | "center" | "right">("left");
  const [cellPaddingPx, setCellPaddingPx] = useState(6);
  const [borderPreset, setBorderPreset] = useState<CellBorderPreset>("all");
  const [borderColor, setBorderColor] = useState("#64748B");
  const [borderWidthPx, setBorderWidthPx] = useState(1);
  const [cellBg, setCellBg] = useState("");
  const [repeatHeaderRow, setRepeatHeaderRow] = useState(false);

  useEffect(() => {
    if (!open || !editor) return;
    const tAttrs = editor.getAttributes("table");
    const wPx = Number(tAttrs.tableWidthPx);
    if (Number.isFinite(wPx) && wPx > 0) {
      setWidthUnit("cm");
      setTableWidthVal((wPx / CM_TO_PX).toFixed(2));
    } else {
      setWidthUnit("%");
      setTableWidthVal(String(Number(tAttrs.tableWidthPct) || 100));
    }
    const indPx = Number(tAttrs.tableIndentPx) || 0;
    setTableIndentCm((indPx / CM_TO_PX).toFixed(2));
    setTableAlign(
      ((tAttrs.tableAlign as "left" | "center" | "right") || "left")
    );
    setCellPaddingPx(Number(tAttrs.cellPaddingPx) || 6);
    setBorderPreset(tAttrs.dataLayout ? "none" : "all");
    setRepeatHeaderRow(Boolean(tAttrs.repeatHeaderRow));
    setCellBg(
      (editor.getAttributes("tableCell").backgroundColor as string) || ""
    );
  }, [open, editor]);

  const handleApply = () => {
    if (!editor) return;
    const indentCmNum = parseFloat(tableIndentCm.replace(",", "."));
    const tableIndentPx = Number.isFinite(indentCmNum)
      ? Math.max(-160, Math.min(360, Math.round(indentCmNum * CM_TO_PX)))
      : 0;

    const widthNum = parseFloat(tableWidthVal.replace(",", "."));
    const chain = editor.chain().focus();

    if (widthUnit === "cm" && Number.isFinite(widthNum) && widthNum > 0) {
      const nextWidthPx = Math.max(
        72,
        Math.min(720, Math.round(widthNum * CM_TO_PX))
      );
      chain.setTableProperties({
        tableWidthPx: nextWidthPx,
        tableIndentPx,
        tableAlign: tableIndentPx !== 0 ? "left" : tableAlign,
        cellPaddingPx: Math.max(0, Math.min(24, cellPaddingPx)),
        repeatHeaderRow,
        dataLayout: borderPreset === "none" ? "borderless" : null,
      });

      // Proportionally scale existing cell colwidths on the active table node
      const { $from } = editor.state.selection;
      let tablePos: number | null = null;
      for (let d = $from.depth; d > 0; d--) {
        if ($from.node(d).type.name === "table") {
          tablePos = $from.before(d);
          break;
        }
      }
      if (tablePos !== null) {
        const tableNode = editor.state.doc.nodeAt(tablePos);
        const firstRow = tableNode?.firstChild;
        if (tableNode && firstRow) {
          const origWidths: number[] = [];
          for (let c = 0; c < firstRow.childCount; c++) {
            const cell = firstRow.child(c);
            const span = Math.max(1, Number(cell.attrs.colspan ?? 1) || 1);
            const cw = cell.attrs.colwidth as number[] | null | undefined;
            for (let k = 0; k < span; k++) {
              origWidths.push(cw?.[k] && cw[k] > 0 ? cw[k] : 120);
            }
          }
          const origTotal = origWidths.reduce((s, w) => s + w, 0);
          if (origTotal > 0) {
            const ratio = nextWidthPx / origTotal;
            const scaled = origWidths.map((w) => Math.max(24, Math.round(w * ratio)));
            const tr = editor.state.tr;
            let rowOffset = tablePos + 1;
            for (let r = 0; r < tableNode.childCount; r++) {
              const rowNode = tableNode.child(r);
              let cellOffset = rowOffset + 1;
              let colCursor = 0;
              for (let c = 0; c < rowNode.childCount; c++) {
                const cellNode = rowNode.child(c);
                const span = Math.max(1, Number(cellNode.attrs.colspan ?? 1) || 1);
                tr.setNodeMarkup(cellOffset, undefined, {
                  ...cellNode.attrs,
                  colwidth: scaled.slice(colCursor, colCursor + span),
                });
                colCursor += span;
                cellOffset += cellNode.nodeSize;
              }
              rowOffset += rowNode.nodeSize;
            }
            editor.view.dispatch(tr);
          }
        }
      }
    } else {
      const pct = Number.isFinite(widthNum)
        ? Math.max(25, Math.min(100, Math.round(widthNum)))
        : 100;
      chain.setTableProperties({
        tableWidthPct: pct,
        tableWidthPx: null,
        tableIndentPx,
        tableAlign: tableIndentPx !== 0 ? "left" : tableAlign,
        cellPaddingPx: Math.max(0, Math.min(24, cellPaddingPx)),
        repeatHeaderRow,
        dataLayout: borderPreset === "none" ? "borderless" : null,
      });
    }

    chain.applyTableBorderPreset(borderPreset, borderColor, borderWidthPx);
    if (cellBg) chain.setCellBackground(cellBg);
    chain.run();
    onClose();
  };

  return (
    <Modal
      open={open}
      title="Thuộc tính bảng"
      description="Điều chỉnh vị trí (tblInd), độ rộng tổng bảng (cm hoặc %), căn lề, khoảng đệm ô, đường viền và lặp lại tiêu đề."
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
            <span className="font-medium text-workspace-muted">
              Thụt lề trái bảng (tblInd, cm)
            </span>
            <input
              type="number"
              min={-5}
              max={10}
              step={0.1}
              value={tableIndentCm}
              onChange={(e) => setTableIndentCm(e.target.value)}
              className="h-8 px-2 rounded-lg border border-workspace-border tabular-nums"
              placeholder="Ví dụ: -0.5 hoặc 1.2"
            />
          </label>
          <label className="flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">
              Căn vị trí bảng
            </span>
            <select
              value={tableAlign}
              onChange={(e) => {
                const next = e.target.value as "left" | "center" | "right";
                setTableAlign(next);
                if (next !== "left") setTableIndentCm("0");
              }}
              className="h-8 px-2 rounded-lg border border-workspace-border bg-white"
            >
              <option value="left">Trái</option>
              <option value="center">Giữa trang</option>
              <option value="right">Phải</option>
            </select>
          </label>
        </div>

        <div className="grid grid-cols-2 gap-2.5">
          <label className="flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">
              Độ rộng tổng bảng
            </span>
            <div className="flex items-center gap-1">
              <input
                type="number"
                min={widthUnit === "cm" ? 2 : 25}
                max={widthUnit === "cm" ? 20 : 100}
                step={widthUnit === "cm" ? 0.1 : 1}
                value={tableWidthVal}
                onChange={(e) => setTableWidthVal(e.target.value)}
                className="flex-1 h-8 px-2 rounded-lg border border-workspace-border tabular-nums"
              />
              <select
                value={widthUnit}
                onChange={(e) => {
                  const nextUnit = e.target.value as "%" | "cm";
                  setWidthUnit(nextUnit);
                  setTableWidthVal(nextUnit === "cm" ? "16.0" : "100");
                }}
                className="h-8 px-1.5 rounded-lg border border-workspace-border bg-white"
              >
                <option value="%">%</option>
                <option value="cm">cm</option>
              </select>
            </div>
          </label>
          <label className="flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">
              Đệm trong ô (px)
            </span>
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
