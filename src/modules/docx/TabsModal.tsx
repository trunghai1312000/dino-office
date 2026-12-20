import { useEffect, useState } from "react";
import type { Editor } from "@tiptap/react";
import { Check, Plus, Trash2 } from "lucide-react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";
import type {
  TabLeader,
  TabStopAlign,
  TabStopDef,
} from "@/modules/docx/types";

interface TabsModalProps {
  open: boolean;
  editor: Editor | null;
  onClose: () => void;
}

export function TabsModal({ open, editor, onClose }: TabsModalProps) {
  const [stops, setStops] = useState<TabStopDef[]>([]);
  const [posCm, setPosCm] = useState("9.5");
  const [align, setAlign] = useState<TabStopAlign>("left");
  const [leader, setLeader] = useState<TabLeader>("dot");

  useEffect(() => {
    if (!open || !editor) return;
    const raw = editor.state.selection.$from.parent.attrs.tabStops as
      | TabStopDef[]
      | null;
    setStops(Array.isArray(raw) ? [...raw] : []);
  }, [open, editor]);

  const handleAdd = () => {
    const val = Math.max(0.5, Math.min(18, parseFloat(posCm.replace(",", ".")) || 9.5));
    const rounded = Math.round(val * 100) / 100;
    setStops((prev) => {
      const next = prev.filter((s) => Math.abs(s.posCm - rounded) > 0.15);
      next.push({ posCm: rounded, align, leader });
      return next.sort((a, b) => a.posCm - b.posCm);
    });
  };

  const handleSave = () => {
    if (!editor) return;
    editor.chain().focus().setTabStops(stops).run();
    onClose();
  };

  return (
    <Modal
      open={open}
      title="Điểm dừng Tab & Đường dẫn (Tab Stops)"
      description="Căn thẳng các trường như 'Họ và tên: ... Ngày sinh: ...' bằng Tab Stop và dấu chấm dẫn (......) chuẩn Word."
      onClose={onClose}
      footer={
        <>
          <Button
            variant="ghost"
            size="sm"
            onClick={() => setStops([])}
            className="mr-auto text-status-danger"
          >
            Xóa tất cả
          </Button>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            icon={<Check className="w-3.5 h-3.5" />}
            onClick={handleSave}
          >
            Lưu Tab Stops
          </Button>
        </>
      }
    >
      <div className="flex flex-col gap-3 text-xs">
        <div className="grid grid-cols-12 gap-2 items-end">
          <label className="col-span-3 flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Vị trí (cm)</span>
            <input
              type="number"
              step="0.5"
              min={0.5}
              max={18}
              value={posCm}
              onChange={(e) => setPosCm(e.target.value)}
              className="h-8 px-2 rounded-lg border border-workspace-border tabular-nums"
            />
          </label>
          <label className="col-span-3 flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Căn</span>
            <select
              value={align}
              onChange={(e) => setAlign(e.target.value as TabStopAlign)}
              className="h-8 px-1.5 rounded-lg border border-workspace-border bg-white"
            >
              <option value="left">Trái</option>
              <option value="center">Giữa</option>
              <option value="right">Phải</option>
            </select>
          </label>
          <label className="col-span-4 flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Đường dẫn</span>
            <select
              value={leader}
              onChange={(e) => setLeader(e.target.value as TabLeader)}
              className="h-8 px-1.5 rounded-lg border border-workspace-border bg-white"
            >
              <option value="none">Không</option>
              <option value="dot">Chấm (......)</option>
              <option value="underscore">Gạch dưới (______)</option>
              <option value="dash">Gạch ngang (------)</option>
            </select>
          </label>
          <Button
            variant="secondary"
            size="sm"
            className="col-span-2 h-8"
            icon={<Plus className="w-3.5 h-3.5" />}
            onClick={handleAdd}
          >
            Thêm
          </Button>
        </div>

        <div className="rounded-lg border border-workspace-border divide-y divide-slate-100 max-h-48 overflow-y-auto">
          {stops.length === 0 ? (
            <div className="py-5 text-center text-workspace-muted">
              Chưa có điểm dừng Tab nào. Có thể bấm trực tiếp lên thước kẻ để thêm nhanh.
            </div>
          ) : (
            stops.map((stop, idx) => (
              <div
                key={`${stop.posCm}-${idx}`}
                className="px-3 py-2 flex items-center justify-between gap-2 bg-white"
              >
                <div className="flex items-center gap-3 tabular-nums">
                  <strong className="text-workspace-ink w-16">
                    {stop.posCm.toFixed(2)} cm
                  </strong>
                  <span className="text-workspace-muted">
                    {stop.align === "left"
                      ? "Căn trái"
                      : stop.align === "center"
                        ? "Căn giữa"
                        : "Căn phải"}
                  </span>
                  <span className="text-slate-500">
                    {stop.leader === "dot"
                      ? "......"
                      : stop.leader === "underscore"
                        ? "______"
                        : stop.leader === "dash"
                          ? "------"
                          : "(Không dẫn)"}
                  </span>
                </div>
                <button
                  type="button"
                  onClick={() =>
                    setStops((prev) => prev.filter((_, i) => i !== idx))
                  }
                  aria-label="Xóa điểm dừng tab"
                  className="p-1 rounded text-slate-400 hover:text-status-danger hover:bg-red-50"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                </button>
              </div>
            ))
          )}
        </div>
      </div>
    </Modal>
  );
}
