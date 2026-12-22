import { useEffect, useMemo, useState } from "react";
import type { Editor } from "@tiptap/react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";
import {
  FORMULA_FUNCTIONS,
  FORMULA_NUMBER_FORMATS,
  buildFormulaInstr,
  evaluateTableFormula,
  extractActiveTableGrid,
  sortActiveEditorTable,
  suggestDefaultFormula,
} from "@/modules/docx/features/tableFormulaEngine";

// ================= Table Sort Dialog =================

interface TableSortDialogProps {
  open: boolean;
  editor: Editor | null;
  onClose: () => void;
  onDone: (msg: string, isError?: boolean) => void;
}

export function TableSortDialog({
  open,
  editor,
  onClose,
  onDone,
}: TableSortDialogProps) {
  const [colIndex, setColIndex] = useState(0);
  const [type, setType] = useState<"text" | "number" | "date">("text");
  const [direction, setDirection] = useState<"asc" | "desc">("asc");
  const [hasHeaderRow, setHasHeaderRow] = useState(true);

  const tableInfo = useMemo(() => {
    if (!open || !editor) return null;
    return extractActiveTableGrid(editor);
  }, [open, editor]);

  useEffect(() => {
    if (open) setColIndex(0);
  }, [open]);

  const handleApply = () => {
    if (!editor) return;
    const res = sortActiveEditorTable(editor, {
      colIndex,
      type,
      direction,
      hasHeaderRow,
    });
    if ("error" in res) {
      onDone(res.error, true);
    } else {
      onDone(`Đã sắp xếp ${res.sortedRows} hàng dữ liệu trong bảng.`);
      onClose();
    }
  };

  return (
    <Modal
      open={open}
      title="Sắp xếp dữ liệu bảng"
      onClose={onClose}
      footer={
        <>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            disabled={!tableInfo}
            onClick={handleApply}
          >
            Sắp xếp
          </Button>
        </>
      }
    >
      {!tableInfo ? (
        <div className="text-xs text-slate-500 py-4 text-center">
          Vui lòng đặt con trỏ bên trong một bảng trước khi sắp xếp.
        </div>
      ) : (
        <div className="space-y-3 text-xs">
          <div>
            <label className="block text-[11px] font-medium text-workspace-muted mb-1">
              Sắp xếp theo cột
            </label>
            <select
              value={colIndex}
              onChange={(e) => setColIndex(Number(e.target.value))}
              className="w-full h-8 px-2 rounded-md border border-workspace-border text-xs bg-white"
            >
              {tableInfo.headers.map((h, i) => (
                <option key={i} value={i}>
                  {h}
                </option>
              ))}
            </select>
          </div>

          <div className="grid grid-cols-2 gap-3">
            <div>
              <label className="block text-[11px] font-medium text-workspace-muted mb-1">
                Kiểu dữ liệu
              </label>
              <select
                value={type}
                onChange={(e) =>
                  setType(e.target.value as "text" | "number" | "date")
                }
                className="w-full h-8 px-2 rounded-md border border-workspace-border text-xs bg-white"
              >
                <option value="text">Văn bản (A → Z tiếng Việt)</option>
                <option value="number">Số học</option>
                <option value="date">Ngày tháng (dd/mm/yyyy)</option>
              </select>
            </div>
            <div>
              <label className="block text-[11px] font-medium text-workspace-muted mb-1">
                Thứ tự
              </label>
              <select
                value={direction}
                onChange={(e) =>
                  setDirection(e.target.value as "asc" | "desc")
                }
                className="w-full h-8 px-2 rounded-md border border-workspace-border text-xs bg-white"
              >
                <option value="asc">Tăng dần</option>
                <option value="desc">Giảm dần</option>
              </select>
            </div>
          </div>

          <label className="flex items-center gap-2 text-slate-700 cursor-pointer">
            <input
              type="checkbox"
              checked={hasHeaderRow}
              onChange={(e) => setHasHeaderRow(e.target.checked)}
              className="rounded border-slate-300"
            />
            Hàng đầu tiên là hàng tiêu đề (giữ cố định)
          </label>
        </div>
      )}
    </Modal>
  );
}

// ================= Table Formula Dialog =================

interface TableFormulaDialogProps {
  open: boolean;
  editor: Editor | null;
  onClose: () => void;
  onInsertResult: (formatted: string, instr: string) => void;
}

export function TableFormulaDialog({
  open,
  editor,
  onClose,
  onInsertResult,
}: TableFormulaDialogProps) {
  const [expr, setExpr] = useState("=SUM(ABOVE)");
  const [format, setFormat] = useState("#,##0.00");

  const tableInfo = useMemo(() => {
    if (!open || !editor) return null;
    return extractActiveTableGrid(editor);
  }, [open, editor]);

  useEffect(() => {
    if (!open || !tableInfo) return;
    setExpr(suggestDefaultFormula(tableInfo.grid, tableInfo.self));
  }, [open, tableInfo]);

  const instr = buildFormulaInstr(expr, format);
  const preview = useMemo(() => {
    if (!tableInfo) return null;
    return evaluateTableFormula(instr, tableInfo.grid, tableInfo.self);
  }, [tableInfo, instr]);

  const canInsert = Boolean(preview && "formatted" in preview);

  return (
    <Modal
      open={open}
      title="Chèn công thức trong bảng (Formula)"
      onClose={onClose}
      footer={
        <>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            disabled={!canInsert}
            onClick={() => {
              if (!preview || !("formatted" in preview)) return;
              onInsertResult(preview.formatted, instr);
              onClose();
            }}
          >
            Chèn kết quả
          </Button>
        </>
      }
    >
      {!tableInfo ? (
        <div className="text-xs text-slate-500 py-4 text-center">
          Vui lòng đặt con trỏ bên trong ô bảng muốn tính toán.
        </div>
      ) : (
        <div className="space-y-3 text-xs">
          <div>
            <label className="block text-[11px] font-medium text-workspace-muted mb-1">
              Công thức (hỗ trợ ABOVE, BELOW, LEFT, RIGHT, A1:B3)
            </label>
            <input
              type="text"
              value={expr}
              onChange={(e) => setExpr(e.target.value)}
              placeholder="=SUM(ABOVE)"
              className="w-full h-8 px-2.5 rounded-md border border-workspace-border font-mono text-xs"
            />
          </div>

          <div className="grid grid-cols-2 gap-3">
            <div>
              <label className="block text-[11px] font-medium text-workspace-muted mb-1">
                Định dạng số
              </label>
              <select
                value={format}
                onChange={(e) => setFormat(e.target.value)}
                className="w-full h-8 px-2 rounded-md border border-workspace-border text-xs bg-white"
              >
                <option value="">Tự động</option>
                {FORMULA_NUMBER_FORMATS.map((f) => (
                  <option key={f} value={f}>
                    {f}
                  </option>
                ))}
              </select>
            </div>
            <div>
              <label className="block text-[11px] font-medium text-workspace-muted mb-1">
                Chèn hàm
              </label>
              <select
                defaultValue=""
                onChange={(e) => {
                  const fn = e.target.value;
                  if (fn) {
                    setExpr(`=${fn}(ABOVE)`);
                    e.target.value = "";
                  }
                }}
                className="w-full h-8 px-2 rounded-md border border-workspace-border text-xs bg-white"
              >
                <option value="">Chọn hàm...</option>
                {FORMULA_FUNCTIONS.map((fn) => (
                  <option key={fn} value={fn}>
                    {fn}
                  </option>
                ))}
              </select>
            </div>
          </div>

          <div className="rounded-lg border border-slate-200 bg-slate-50 px-3 py-2 flex items-center justify-between">
            <span className="text-[11px] text-slate-500">
              Ô hiện tại: R{tableInfo.self.row + 1}C{tableInfo.self.col + 1}
            </span>
            {!preview ? null : "error" in preview ? (
              <span className="text-[11px] text-status-danger">
                {preview.error}
              </span>
            ) : (
              <span className="text-sm font-bold text-blue-700 tabular-nums">
                Kết quả: {preview.formatted}
              </span>
            )}
          </div>
        </div>
      )}
    </Modal>
  );
}
