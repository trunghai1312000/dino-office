import { Calendar, X } from "lucide-react";
import { MM_TO_PX, type DocxDocumentConfig } from "@/modules/docx/types";

export type HfVariant = "default" | "first" | "even";

interface HeaderFooterAreaProps {
  kind: "header" | "footer";
  config: DocxDocumentConfig;
  pageCount: number;
  active: boolean;
  activeVariant: HfVariant;
  onActivate: () => void;
  onDeactivate: () => void;
  onChangeVariant: (variant: HfVariant) => void;
  onChangeConfig: (partial: Partial<DocxDocumentConfig>) => void;
}

export function HeaderFooterArea({
  kind,
  config,
  pageCount,
  active,
  activeVariant,
  onActivate,
  onDeactivate,
  onChangeVariant,
  onChangeConfig,
}: HeaderFooterAreaProps) {
  const isHeader = kind === "header";
  const effectiveVariant: HfVariant =
    activeVariant === "first" && !config.differentFirstPage
      ? "default"
      : activeVariant === "even" && !config.differentOddEven
        ? "default"
        : activeVariant;

  const textKey: keyof DocxDocumentConfig = isHeader
    ? effectiveVariant === "first"
      ? "headerFirstText"
      : effectiveVariant === "even"
        ? "headerEvenText"
        : "headerText"
    : effectiveVariant === "first"
      ? "footerFirstText"
      : effectiveVariant === "even"
        ? "footerEvenText"
        : "footerText";

  const currentText = String(config[textKey] ?? "");
  const pageNumHere =
    config.pageNumberEnabled &&
    ((isHeader && config.pageNumberPosition === "top") ||
      (!isHeader && config.pageNumberPosition === "bottom"));

  const showStaticPreview =
    !active &&
    ((isHeader &&
      (Boolean(config.headerText) ||
        Boolean(config.headerFirstText && config.differentFirstPage) ||
        (pageNumHere && !config.differentFirstPage))) ||
      (!isHeader &&
        pageCount === 1 &&
        (Boolean(config.footerText) ||
          Boolean(config.footerFirstText && config.differentFirstPage) ||
          (pageNumHere && !config.differentFirstPage))));

  if (!active && !showStaticPreview) return null;

  const posStyle: React.CSSProperties = isHeader
    ? {
        top: `${Math.max(8, Math.round(config.margins.top * MM_TO_PX * 0.25))}px`,
        left: `${Math.round(config.margins.left * MM_TO_PX)}px`,
        right: `${Math.round(config.margins.right * MM_TO_PX)}px`,
      }
    : {
        bottom: `${Math.max(8, Math.round(config.margins.bottom * MM_TO_PX * 0.25))}px`,
        left: `${Math.round(config.margins.left * MM_TO_PX)}px`,
        right: `${Math.round(config.margins.right * MM_TO_PX)}px`,
      };

  if (!active) {
    const previewText = config.differentFirstPage
      ? isHeader
        ? config.headerFirstText || config.headerText
        : config.footerFirstText || config.footerText
      : isHeader
        ? config.headerText
        : config.footerText;
    const showNumOnPage1 = pageNumHere && !config.differentFirstPage;

    return (
      <div
        data-header-footer={kind}
        onDoubleClick={onActivate}
        style={posStyle}
        title="Nhấp đúp để chỉnh sửa trực tiếp"
        className={`no-print absolute z-10 text-[10px] text-slate-500 cursor-pointer hover:text-workspace-primary vn-hf-align-${config.pageNumberAlign} flex items-center gap-2`}
      >
        {previewText && <span>{previewText}</span>}
        {showNumOnPage1 && (
          <span>
            {config.pageNumberFormat === "page-of-total"
              ? `Trang 1 / ${pageCount}`
              : "1"}
          </span>
        )}
      </div>
    );
  }

  return (
    <div
      data-header-footer={kind}
      style={posStyle}
      className="vn-hf-inline-zone no-print absolute z-30 p-1.5 text-[11px] shadow-sm"
      onKeyDown={(e) => {
        if (e.key === "Escape") onDeactivate();
      }}
    >
      <div className="flex flex-wrap items-center justify-between gap-1.5 mb-1 text-[10px]">
        <div className="flex items-center gap-1 flex-wrap">
          <span className="font-semibold text-blue-700 mr-1">
            {isHeader ? "Đầu trang" : "Chân trang"}:
          </span>
          {(
            [
              { id: "default", label: config.differentOddEven ? "Trang lẻ" : "Mặc định", show: true },
              { id: "first", label: "Trang đầu", show: config.differentFirstPage },
              { id: "even", label: "Trang chẵn", show: Boolean(config.differentOddEven) },
            ] as Array<{ id: HfVariant; label: string; show: boolean }>
          )
            .filter((v) => v.show)
            .map((v) => (
              <button
                key={v.id}
                type="button"
                onClick={() => onChangeVariant(v.id)}
                className={`px-1.5 py-0.5 rounded border ${
                  effectiveVariant === v.id
                    ? "bg-blue-600 text-white border-blue-600 font-medium"
                    : "bg-white text-slate-600 border-slate-200 hover:bg-slate-50"
                }`}
              >
                {v.label}
              </button>
            ))}
        </div>

        <div className="flex items-center gap-2 text-slate-600">
          <label className="flex items-center gap-1 cursor-pointer">
            <input
              type="checkbox"
              checked={config.differentFirstPage}
              onChange={(e) =>
                onChangeConfig({ differentFirstPage: e.target.checked })
              }
            />
            Khác trang đầu
          </label>
          <label className="flex items-center gap-1 cursor-pointer">
            <input
              type="checkbox"
              checked={Boolean(config.differentOddEven)}
              onChange={(e) =>
                onChangeConfig({ differentOddEven: e.target.checked })
              }
            />
            Chẵn/lẻ
          </label>
          <button
            type="button"
            title="Chèn ngày hôm nay"
            onClick={() => {
              const today = new Date().toLocaleDateString("vi-VN");
              onChangeConfig({
                [textKey]: currentText ? `${currentText} · ${today}` : today,
              });
            }}
            className="px-1.5 py-0.5 rounded border border-slate-200 bg-white hover:bg-blue-50 text-slate-700 inline-flex items-center gap-0.5"
          >
            <Calendar className="w-2.5 h-2.5" /> Ngày
          </button>
          <button
            type="button"
            title="Đóng chế độ sửa (Esc)"
            onClick={onDeactivate}
            className="p-0.5 rounded hover:bg-slate-200 text-slate-600"
          >
            <X className="w-3 h-3" />
          </button>
        </div>
      </div>

      <input
        type="text"
        value={currentText}
        onChange={(e) => onChangeConfig({ [textKey]: e.target.value })}
        placeholder={`Nhập nội dung ${isHeader ? "đầu trang" : "chân trang"} (${
          effectiveVariant === "first"
            ? "Trang đầu"
            : effectiveVariant === "even"
              ? "Trang chẵn"
              : "Mặc định / Trang lẻ"
        })...`}
        className="w-full h-7 px-2 rounded border border-blue-200 bg-white text-[11px] text-slate-800 focus:outline-none focus:ring-1 focus:ring-blue-400"
      />
    </div>
  );
}
