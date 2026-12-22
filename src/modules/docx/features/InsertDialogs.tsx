import { useMemo, useState } from "react";
import { Check, Search } from "lucide-react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";
import {
  DATE_TIME_FORMAT_IDS,
  OFFLINE_SVG_ICONS,
  formatVietnameseDateTime,
  iconToDataUrl,
  type DateTimeFormatId,
  type OfflineIconDef,
} from "@/modules/docx/features/designPresets";

/* ----------------------------- Drop Cap Dialog ---------------------------- */

export function DropCapDialog({
  open,
  onApply,
  onClose,
}: {
  open: boolean;
  onApply: (opts: { position: "none" | "drop" | "margin"; lines: number; fontFamily: string }) => void;
  onClose: () => void;
}) {
  const [position, setPosition] = useState<"none" | "drop" | "margin">("drop");
  const [lines, setLines] = useState(3);
  const [fontFamily, setFontFamily] = useState("Times New Roman");

  return (
    <Modal
      open={open}
      title="Chữ cái lớn đầu đoạn (Drop Cap)"
      description="Phóng to chữ cái đầu tiên của đoạn văn đang chọn theo phong cách báo chí / sách."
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
              onApply({ position, lines: Math.max(2, Math.min(6, lines)), fontFamily });
              onClose();
            }}
          >
            Áp dụng
          </Button>
        </>
      }
    >
      <div className="space-y-3 text-xs">
        <div className="grid grid-cols-3 gap-2">
          {(
            [
              ["none", "Không có"],
              ["drop", "Thả trong đoạn"],
              ["margin", "Ngoài lề"],
            ] as const
          ).map(([id, label]) => (
            <button
              key={id}
              type="button"
              onClick={() => setPosition(id)}
              className={`h-9 rounded-lg border font-medium ${
                position === id
                  ? "border-blue-500 bg-blue-50 text-blue-700"
                  : "border-slate-200 hover:bg-slate-50"
              }`}
            >
              {label}
            </button>
          ))}
        </div>

        <fieldset disabled={position === "none"} className="grid grid-cols-2 gap-3 disabled:opacity-45">
          <label className="block">
            <span className="block mb-1 font-medium">Phông chữ</span>
            <select
              className="h-8 w-full px-2 rounded-lg border border-workspace-border bg-white"
              value={fontFamily}
              onChange={(e) => setFontFamily(e.target.value)}
            >
              <option value="Times New Roman">Times New Roman</option>
              <option value="Georgia">Georgia</option>
              <option value="Be Vietnam Pro">Be Vietnam Pro</option>
              <option value="Arial">Arial</option>
            </select>
          </label>
          <label className="block">
            <span className="block mb-1 font-medium">Số dòng phủ (2–6)</span>
            <input
              type="number"
              min={2}
              max={6}
              className="h-8 w-full px-2 rounded-lg border border-workspace-border"
              value={lines}
              onChange={(e) => setLines(Number(e.target.value) || 3)}
            />
          </label>
        </fieldset>
      </div>
    </Modal>
  );
}

/* ---------------------------- Date & Time Dialog -------------------------- */

export function DateTimeDialog({
  open,
  onInsert,
  onClose,
}: {
  open: boolean;
  onInsert: (text: string) => void;
  onClose: () => void;
}) {
  const [selected, setSelected] = useState<DateTimeFormatId>("vi-long");
  const now = useMemo(() => new Date(), [open]);

  const insert = (fmtId: DateTimeFormatId) => {
    onInsert(formatVietnameseDateTime(now, fmtId));
    onClose();
  };

  return (
    <Modal
      open={open}
      title="Chèn Ngày & Giờ"
      description="Chọn định dạng ngày giờ để chèn tại vị trí con trỏ."
      onClose={onClose}
      footer={
        <>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button variant="primary" size="sm" onClick={() => insert(selected)}>
            Chèn
          </Button>
        </>
      }
    >
      <div className="border border-workspace-border rounded-lg overflow-hidden divide-y divide-slate-100 max-h-[260px] overflow-y-auto text-xs">
        {DATE_TIME_FORMAT_IDS.map((id) => {
          const text = formatVietnameseDateTime(now, id);
          return (
            <button
              key={id}
              type="button"
              onClick={() => setSelected(id)}
              onDoubleClick={() => insert(id)}
              className={`w-full text-left px-3 py-2 transition-colors ${
                selected === id
                  ? "bg-blue-50 text-blue-800 font-medium"
                  : "hover:bg-slate-50 text-slate-800"
              }`}
            >
              {text}
            </button>
          );
        })}
      </div>
    </Modal>
  );
}

/* ------------------------------ Icons Dialog ------------------------------ */

const ICON_CATEGORIES: readonly ("Tất cả" | OfflineIconDef["category"])[] = [
  "Tất cả",
  "Văn phòng",
  "Đánh dấu",
  "Mũi tên",
  "Giao tiếp",
  "Thời gian",
  "Biểu đồ",
];

export function IconsDialog({
  open,
  onInsert,
  onClose,
}: {
  open: boolean;
  onInsert: (dataUrl: string, label: string, size: number) => void;
  onClose: () => void;
}) {
  const [query, setQuery] = useState("");
  const [category, setCategory] = useState<"Tất cả" | OfflineIconDef["category"]>("Tất cả");
  const [color, setColor] = useState("#2563EB");
  const [size, setSize] = useState(32);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    return OFFLINE_SVG_ICONS.filter((ic) => {
      if (category !== "Tất cả" && ic.category !== category) return false;
      if (!q) return true;
      return ic.label.toLowerCase().includes(q) || ic.category.toLowerCase().includes(q);
    });
  }, [query, category]);

  return (
    <Modal
      open={open}
      title="Chèn biểu tượng"
      description="Chọn biểu tượng để chèn trực tiếp vào văn bản."
      onClose={onClose}
      footer={
        <Button variant="secondary" size="sm" onClick={onClose}>
          Đóng
        </Button>
      }
    >
      <div className="space-y-3 text-xs">
        <div className="flex flex-wrap items-center gap-2">
          <div className="relative flex-1 min-w-[160px]">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2" />
            <input
              autoFocus
              className="h-8 w-full pl-8 pr-2.5 rounded-lg border border-workspace-border"
              placeholder="Tìm biểu tượng…"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
            />
          </div>
          <label className="flex items-center gap-1.5">
            <span>Màu</span>
            <input
              type="color"
              value={color}
              onChange={(e) => setColor(e.target.value)}
              className="w-7 h-7 rounded border border-slate-200 p-0.5"
            />
          </label>
          <select
            className="h-8 px-2 rounded-lg border border-workspace-border bg-white"
            value={size}
            onChange={(e) => setSize(Number(e.target.value))}
          >
            {[20, 24, 32, 48, 64].map((s) => (
              <option key={s} value={s}>
                {s}px
              </option>
            ))}
          </select>
        </div>

        <div className="flex flex-wrap gap-1">
          {ICON_CATEGORIES.map((cat) => (
            <button
              key={cat}
              type="button"
              onClick={() => setCategory(cat)}
              className={`px-2 py-1 rounded text-[11px] border ${
                category === cat
                  ? "bg-blue-600 text-white border-blue-600"
                  : "border-slate-200 text-slate-600 hover:bg-slate-50"
              }`}
            >
              {cat}
            </button>
          ))}
        </div>

        <div className="grid grid-cols-6 gap-2 max-h-[240px] overflow-y-auto pr-1">
          {filtered.map((ic) => (
            <button
              key={ic.id}
              type="button"
              title={ic.label}
              onClick={() => {
                onInsert(iconToDataUrl(ic.path, color, size), ic.label, size);
                onClose();
              }}
              className="flex flex-col items-center justify-center gap-1 p-2 rounded-lg border border-slate-200 hover:border-blue-500 hover:bg-blue-50 transition-colors"
            >
              <svg
                width={22}
                height={22}
                viewBox="0 0 24 24"
                fill="none"
                stroke={color}
                strokeWidth="2"
                strokeLinecap="round"
                strokeLinejoin="round"
                dangerouslySetInnerHTML={{ __html: ic.path }}
              />
              <span className="text-[9.5px] text-slate-600 truncate w-full text-center">
                {ic.label}
              </span>
            </button>
          ))}
        </div>
      </div>
    </Modal>
  );
}
