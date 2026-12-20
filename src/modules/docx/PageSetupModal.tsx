import { useEffect, useState } from "react";
import { Check } from "lucide-react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";
import { PAGE_MARGIN_PRESETS } from "@/modules/docx/nd30Builder";
import {
  PAPER_SIZES_MM,
  type DocxDocumentConfig,
  type PageMarginsMm,
  type PageOrientation,
  type PaperSize,
} from "@/modules/docx/types";

interface PageSetupModalProps {
  open: boolean;
  config: DocxDocumentConfig;
  onClose: () => void;
  onApply: (partial: Partial<DocxDocumentConfig>) => void;
}

function clampMm(val: number): number {
  if (!Number.isFinite(val)) return 20;
  return Math.max(10, Math.min(55, Math.round(val)));
}

export function PageSetupModal({
  open,
  config,
  onClose,
  onApply,
}: PageSetupModalProps) {
  const [paperSize, setPaperSize] = useState<PaperSize>(config.paperSize);
  const [orientation, setOrientation] = useState<PageOrientation>(
    config.orientation
  );
  const [columns, setColumns] = useState<1 | 2 | 3>(config.columns);
  const [draft, setDraft] = useState<PageMarginsMm>(config.margins);

  useEffect(() => {
    if (!open) return;
    setPaperSize(config.paperSize);
    setOrientation(config.orientation);
    setColumns(config.columns);
    setDraft(config.margins);
  }, [open, config]);

  const isPresetActive = (p: PageMarginsMm) =>
    draft.top === p.top &&
    draft.bottom === p.bottom &&
    draft.left === p.left &&
    draft.right === p.right;

  return (
    <Modal
      open={open}
      title="Thiết lập trang (Page Setup)"
      description="Tùy chỉnh khổ giấy, hướng in, số cột văn bản và căn lề trang theo đơn vị milimét (mm)."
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
            onClick={() => {
              onApply({
                paperSize,
                orientation,
                columns,
                margins: {
                  top: clampMm(draft.top),
                  bottom: clampMm(draft.bottom),
                  left: clampMm(draft.left),
                  right: clampMm(draft.right),
                },
              });
              onClose();
            }}
          >
            Áp dụng
          </Button>
        </>
      }
    >
      <div className="flex flex-col gap-3.5 text-xs">
        <div className="grid grid-cols-3 gap-2">
          <label className="flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Khổ giấy</span>
            <select
              value={paperSize}
              onChange={(e) => setPaperSize(e.target.value as PaperSize)}
              className="h-8 px-2 rounded-lg border border-workspace-border bg-white"
            >
              {(Object.keys(PAPER_SIZES_MM) as PaperSize[]).map((key) => (
                <option key={key} value={key}>
                  {PAPER_SIZES_MM[key].label}
                </option>
              ))}
            </select>
          </label>
          <label className="flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Hướng giấy</span>
            <select
              value={orientation}
              onChange={(e) => setOrientation(e.target.value as PageOrientation)}
              className="h-8 px-2 rounded-lg border border-workspace-border bg-white"
            >
              <option value="portrait">Dọc (Portrait)</option>
              <option value="landscape">Ngang (Landscape)</option>
            </select>
          </label>
          <label className="flex flex-col gap-1">
            <span className="font-medium text-workspace-muted">Số cột</span>
            <select
              value={columns}
              onChange={(e) => setColumns(Number(e.target.value) as 1 | 2 | 3)}
              className="h-8 px-2 rounded-lg border border-workspace-border bg-white"
            >
              <option value={1}>1 cột</option>
              <option value={2}>2 cột</option>
              <option value={3}>3 cột</option>
            </select>
          </label>
        </div>

        <div className="flex flex-col gap-1.5">
          <span className="font-semibold text-workspace-ink">
            Cấu hình lề mẫu
          </span>
          <div className="grid grid-cols-1 sm:grid-cols-2 gap-1.5">
            {PAGE_MARGIN_PRESETS.map((preset) => {
              const active = isPresetActive(preset.margins);
              return (
                <button
                  key={preset.id}
                  type="button"
                  onClick={() => setDraft({ ...preset.margins })}
                  className={`text-left px-2.5 py-2 rounded-lg border transition-colors ${
                    active
                      ? "bg-blue-50 border-workspace-primary text-workspace-primary"
                      : "bg-white border-workspace-border text-workspace-ink hover:bg-slate-50"
                  }`}
                >
                  <div className="font-semibold text-[11px]">{preset.label}</div>
                  <div className="text-[10px] opacity-80 mt-0.5">
                    {preset.description}
                  </div>
                </button>
              );
            })}
          </div>
        </div>

        <div className="grid grid-cols-2 sm:grid-cols-4 gap-2">
          {(
            [
              ["top", "Trên (mm)"],
              ["bottom", "Dưới (mm)"],
              ["left", "Trái (mm)"],
              ["right", "Phải (mm)"],
            ] as const
          ).map(([key, label]) => (
            <label key={key} className="flex flex-col gap-1">
              <span className="font-medium text-workspace-muted">{label}</span>
              <input
                type="number"
                min={10}
                max={55}
                value={draft[key]}
                onChange={(e) =>
                  setDraft((prev) => ({
                    ...prev,
                    [key]: clampMm(Number(e.target.value)),
                  }))
                }
                className="h-8 px-2 rounded-lg border border-workspace-border tabular-nums"
              />
            </label>
          ))}
        </div>
      </div>
    </Modal>
  );
}
