import { useState } from "react";
import type { Editor } from "@tiptap/react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";
import {
  BULLET_STYLE_PRESETS,
  MULTILEVEL_PRESETS,
  ORDERED_STYLE_PRESETS,
} from "@/modules/docx/features/referenceEngine";

interface BulletsNumberingDialogProps {
  open: boolean;
  editor: Editor | null;
  onClose: () => void;
}

type ListTab = "bullet" | "ordered" | "multilevel";

export function BulletsNumberingDialog({
  open,
  editor,
  onClose,
}: BulletsNumberingDialogProps) {
  const [tab, setTab] = useState<ListTab>("bullet");
  const [bulletStyle, setBulletStyle] = useState("disc");
  const [orderedStyle, setOrderedStyle] = useState("decimal");
  const [startAt, setStartAt] = useState(1);
  const [multilevelId, setMultilevelId] = useState("tech");

  const handleApply = () => {
    if (!editor) return;
    if (tab === "bullet") {
      editor.chain().focus().setBulletListStyle(bulletStyle).run();
    } else if (tab === "ordered") {
      editor
        .chain()
        .focus()
        .setOrderedListStyle(orderedStyle, Math.max(1, startAt))
        .run();
    } else {
      const preset = MULTILEVEL_PRESETS.find((p) => p.id === multilevelId);
      if (preset) {
        editor.chain().focus().setOrderedListStyle(preset.rootStyle, 1).run();
      }
    }
    onClose();
  };

  return (
    <Modal
      open={open}
      title="Dấu đầu dòng, Đánh số & Danh sách đa cấp"
      onClose={onClose}
      footer={
        <>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button variant="primary" size="sm" onClick={handleApply}>
            Áp dụng
          </Button>
        </>
      }
    >
      <div className="space-y-3 text-xs">
        <div className="flex border-b border-slate-200">
          {(
            [
              { id: "bullet", label: "Dấu đầu dòng" },
              { id: "ordered", label: "Đánh số" },
              { id: "multilevel", label: "Đa cấp" },
            ] as Array<{ id: ListTab; label: string }>
          ).map((t) => (
            <button
              key={t.id}
              type="button"
              onClick={() => setTab(t.id)}
              className={`px-3 py-1.5 text-xs font-medium border-b-2 transition-colors ${
                tab === t.id
                  ? "border-workspace-primary text-workspace-primary"
                  : "border-transparent text-slate-500 hover:text-slate-800"
              }`}
            >
              {t.label}
            </button>
          ))}
        </div>

        {tab === "bullet" && (
          <div className="grid grid-cols-3 gap-2">
            {BULLET_STYLE_PRESETS.map((b) => (
              <button
                key={b.id}
                type="button"
                onClick={() => setBulletStyle(b.cssType)}
                className={`p-3 rounded-lg border text-center transition-colors ${
                  bulletStyle === b.cssType
                    ? "border-blue-500 bg-blue-50"
                    : "border-slate-200 bg-white hover:bg-slate-50"
                }`}
              >
                <div className="text-xl leading-none mb-1">{b.glyph}</div>
                <div className="text-[11px] text-slate-600">{b.label}</div>
              </button>
            ))}
          </div>
        )}

        {tab === "ordered" && (
          <div className="space-y-3">
            <div className="grid grid-cols-2 gap-2">
              {ORDERED_STYLE_PRESETS.map((o) => (
                <button
                  key={o.id}
                  type="button"
                  onClick={() => setOrderedStyle(o.cssType)}
                  className={`p-2.5 rounded-lg border text-left transition-colors ${
                    orderedStyle === o.cssType
                      ? "border-blue-500 bg-blue-50"
                      : "border-slate-200 bg-white hover:bg-slate-50"
                  }`}
                >
                  <div className="font-semibold text-workspace-ink">
                    {o.sample}
                  </div>
                  <div className="text-[10.5px] text-slate-500">{o.label}</div>
                </button>
              ))}
            </div>
            <div className="flex items-center gap-2 pt-1">
              <label className="text-[11px] font-medium text-workspace-muted">
                Bắt đầu đánh số từ:
              </label>
              <input
                type="number"
                min={1}
                value={startAt}
                onChange={(e) => setStartAt(Math.max(1, Number(e.target.value) || 1))}
                className="w-20 h-8 px-2 rounded-md border border-workspace-border text-xs tabular-nums"
              />
            </div>
          </div>
        )}

        {tab === "multilevel" && (
          <div className="grid grid-cols-3 gap-2">
            {MULTILEVEL_PRESETS.map((m) => (
              <button
                key={m.id}
                type="button"
                onClick={() => setMultilevelId(m.id)}
                className={`p-2.5 rounded-lg border text-left transition-colors ${
                  multilevelId === m.id
                    ? "border-blue-500 bg-blue-50"
                    : "border-slate-200 bg-white hover:bg-slate-50"
                }`}
              >
                <div className="font-semibold text-workspace-ink mb-1">
                  {m.label}
                </div>
                {m.preview.map((line, i) => (
                  <div
                    key={i}
                    style={{ paddingLeft: `${i * 8}px` }}
                    className="text-[10px] text-slate-600 leading-4"
                  >
                    {line}
                  </div>
                ))}
              </button>
            ))}
          </div>
        )}
      </div>
    </Modal>
  );
}
