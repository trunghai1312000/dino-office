import { useEffect, useMemo, useState, type ReactNode } from "react";
import { X } from "lucide-react";
import { BorderStyleTypes } from "@univerjs/core";
import { t } from "@/modules/xlsx/ribbon/vi";
import {
  FONT_FAMILIES,
  NUMBER_FORMAT_PRESETS,
  buildNumberPattern,
  clampZoomPercent,
  numberFormatId,
  parseReference,
  ZOOM_MAX,
  ZOOM_MIN,
  COLOR_PALETTE,
  type NumberCategory,
} from "@/modules/xlsx/ribbon/ribbonUtils";
import {
  currentColumnWidthChars,
  currentRowHeightPt,
  getCtx,
  paste,
  selectReference,
  setBorders,
  setColumnWidthChars,
  setFill,
  setFontColor,
  setFontFamily,
  setFontSize,
  setHorizontalAlign,
  setNumberFormat,
  setRotation,
  setRowHeightPt,
  setVerticalAlign,
  setWrap,
  toggleBold,
  toggleItalic,
  toggleStrike,
  toggleUnderline,
  type BorderKind,
  type HAlign,
  type PasteKind,
  type SheetsApi,
  type VAlign,
} from "@/modules/xlsx/ribbon/sheetCommands";
import type { SheetState } from "@/modules/xlsx/ribbon/useSheetState";

/* --------------------------------- shell ---------------------------------- */

export function Dialog({
  title,
  width = 420,
  onClose,
  footer,
  children,
}: {
  title: string;
  width?: number;
  onClose: () => void;
  footer?: ReactNode;
  children: ReactNode;
}) {
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "Escape") onClose();
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [onClose]);

  return (
    <div
      className="fixed inset-0 z-[60] flex items-center justify-center bg-slate-900/40 p-4"
      role="dialog"
      aria-modal="true"
      aria-label={title}
      onMouseDown={onClose}
    >
      <div
        style={{ width }}
        className="max-w-full rounded-xl bg-white border border-workspace-border shadow-xl overflow-hidden"
        onMouseDown={(e) => e.stopPropagation()}
      >
        <div className="flex items-center justify-between px-5 pt-4 pb-2">
          <h3 className="text-sm font-semibold text-workspace-ink">{title}</h3>
          <button
            type="button"
            onClick={onClose}
            aria-label={t("appClose", "Đóng")}
            className="p-1 rounded-md text-slate-400 hover:text-workspace-ink hover:bg-slate-100"
          >
            <X className="w-4 h-4" />
          </button>
        </div>
        <div className="px-5 py-2 text-xs text-workspace-ink">{children}</div>
        {footer && (
          <div className="flex items-center justify-end gap-2 px-5 py-3 mt-1 bg-slate-50 border-t border-workspace-border">
            {footer}
          </div>
        )}
      </div>
    </div>
  );
}

export const btnPrimary =
  "h-8 px-4 rounded-md bg-workspace-primary text-white text-xs font-medium hover:opacity-90 disabled:opacity-40";
export const btnGhost =
  "h-8 px-4 rounded-md border border-workspace-border bg-white text-xs font-medium hover:bg-slate-50";
export const inputCls =
  "h-8 px-2 rounded-md border border-workspace-border text-xs bg-white focus:outline-none focus:ring-2 focus:ring-blue-200";

/* --------------------------------- go to ---------------------------------- */

export function GoToDialog({
  api,
  onClose,
  onMessage,
}: {
  api: SheetsApi;
  onClose: () => void;
  onMessage: (message: string) => void;
}) {
  const [ref, setRef] = useState("");
  const [error, setError] = useState<string | null>(null);

  const go = () => {
    const text = ref.trim();
    if (!text) {
      setError(t("appGoToEmpty", "Nhập địa chỉ ô."));
      return;
    }
    const ctx = getCtx(api);
    if (!ctx) {
      setError(t("appGoToNotReady", "Sổ làm việc chưa sẵn sàng."));
      return;
    }
    const block = parseReference(text, {
      maxRows: ctx.ws.getMaxRows(),
      maxColumns: ctx.ws.getMaxColumns(),
    });
    if (!block) {
      setError(t("appGoToInvalidAddress", "Địa chỉ không hợp lệ.", { ref: text }));
      return;
    }
    if (!selectReference(api, block)) {
      setError(t("appGoToOutOfBounds", "Nằm ngoài giới hạn trang tính.", { ref: text }));
      return;
    }
    onMessage(`${t("dlgGoToGo", "Đi tới")} ${text.toUpperCase()}`);
    onClose();
  };

  return (
    <Dialog
      title={t("dlgGoToTitle", "Đi tới")}
      width={380}
      onClose={onClose}
      footer={
        <>
          <button type="button" className={btnGhost} onClick={onClose}>
            {t("appCancel", "Hủy")}
          </button>
          <button type="button" className={btnPrimary} onClick={go}>
            {t("dlgGoToGo", "Đi tới")}
          </button>
        </>
      }
    >
      <label className="block mb-1 font-medium">{t("dlgGoToRef", "Tham chiếu")}</label>
      <input
        autoFocus
        className={`${inputCls} w-full`}
        value={ref}
        placeholder={t("dlgGoToRefPlaceholder", "Ví dụ: A1, B2:D5")}
        onChange={(e) => {
          setRef(e.target.value);
          setError(null);
        }}
        onKeyDown={(e) => e.key === "Enter" && go()}
      />
      {error && <p className="mt-2 text-red-600">{error}</p>}
    </Dialog>
  );
}

/* --------------------------------- zoom ----------------------------------- */

const ZOOM_PRESETS = [200, 150, 100, 75, 50, 25];

export function ZoomDialog({
  current,
  onApply,
  onClose,
}: {
  current: number;
  onApply: (percent: number) => void;
  onClose: () => void;
}) {
  const [value, setValue] = useState(String(current));
  const parsed = Number(value);
  const valid = Number.isFinite(parsed) && parsed >= ZOOM_MIN && parsed <= ZOOM_MAX;

  return (
    <Dialog
      title={t("dlgZoomTitle", "Thu phóng")}
      width={340}
      onClose={onClose}
      footer={
        <>
          <button type="button" className={btnGhost} onClick={onClose}>
            {t("appCancel", "Hủy")}
          </button>
          <button
            type="button"
            className={btnPrimary}
            disabled={!valid}
            onClick={() => {
              onApply(clampZoomPercent(parsed));
              onClose();
            }}
          >
            OK
          </button>
        </>
      }
    >
      <p className="mb-2 font-medium">{t("dlgZoomMagnification", "Tỷ lệ thu phóng")}</p>
      <div className="grid grid-cols-3 gap-2 mb-3">
        {ZOOM_PRESETS.map((p) => (
          <label key={p} className="flex items-center gap-1.5 cursor-pointer">
            <input
              type="radio"
              name="vn-zoom"
              checked={Number(value) === p}
              onChange={() => setValue(String(p))}
            />
            {p}%
          </label>
        ))}
      </div>
      <label className="flex items-center gap-2">
        {t("dlgZoomCustom", "Tùy chỉnh")}
        <input
          className={`${inputCls} w-20`}
          type="number"
          min={ZOOM_MIN}
          max={ZOOM_MAX}
          value={value}
          onChange={(e) => setValue(e.target.value)}
        />
        %
      </label>
      {!valid && (
        <p className="mt-2 text-red-600">
          {t("dlgZoomRangeError", "Nhập một số từ {min} đến {max}.", {
            min: ZOOM_MIN,
            max: ZOOM_MAX,
          })}
        </p>
      )}
    </Dialog>
  );
}

/* ------------------------------ row / column ------------------------------ */

export function AxisSizeDialog({
  api,
  axis,
  onClose,
}: {
  api: SheetsApi;
  axis: "row" | "col";
  onClose: () => void;
}) {
  const initial = useMemo(
    () => (axis === "row" ? currentRowHeightPt(api) : currentColumnWidthChars(api)) ?? 15,
    [api, axis]
  );
  const [value, setValue] = useState(String(initial));
  const n = Number(value.replace(",", "."));
  const valid = Number.isFinite(n) && n > 0 && n <= (axis === "row" ? 409 : 255);

  const apply = () => {
    if (!valid) return;
    if (axis === "row") setRowHeightPt(api, n);
    else setColumnWidthChars(api, n);
    onClose();
  };

  return (
    <Dialog
      title={axis === "row" ? t("appRowHeight", "Chiều cao hàng") : t("appColWidth", "Độ rộng cột")}
      width={320}
      onClose={onClose}
      footer={
        <>
          <button type="button" className={btnGhost} onClick={onClose}>
            {t("appCancel", "Hủy")}
          </button>
          <button type="button" className={btnPrimary} disabled={!valid} onClick={apply}>
            OK
          </button>
        </>
      }
    >
      <label className="flex items-center gap-2">
        {axis === "row" ? `${t("appRowHeight", "Chiều cao hàng")} (pt)` : `${t("appColWidth", "Độ rộng cột")} (ký tự)`}
        <input
          autoFocus
          className={`${inputCls} w-24`}
          value={value}
          onChange={(e) => setValue(e.target.value)}
          onKeyDown={(e) => e.key === "Enter" && apply()}
        />
      </label>
    </Dialog>
  );
}

/* ------------------------------ format cells ------------------------------ */

type FcTab = "number" | "alignment" | "font" | "border" | "fill";

const BORDER_STYLES: { id: string; key: string; fallback: string; style: BorderStyleTypes }[] = [
  { id: "thin", key: "dlgFcStyleThin", fallback: "Mỏng", style: BorderStyleTypes.THIN },
  { id: "medium", key: "dlgFcStyleMedium", fallback: "Vừa", style: BorderStyleTypes.MEDIUM },
  { id: "thick", key: "dlgFcStyleThick", fallback: "Dày", style: BorderStyleTypes.THICK },
  { id: "double", key: "dlgFcStyleDouble", fallback: "Nét đôi", style: BorderStyleTypes.DOUBLE },
  { id: "dashed", key: "dlgFcStyleDashed", fallback: "Nét đứt", style: BorderStyleTypes.DASHED },
  { id: "dotted", key: "dlgFcStyleDotted", fallback: "Nét chấm", style: BorderStyleTypes.DOTTED },
  { id: "hair", key: "dlgFcStyleHair", fallback: "Siêu mảnh", style: BorderStyleTypes.HAIR },
];

const BORDER_PRESETS: { kind: BorderKind; key: string; fallback: string }[] = [
  { kind: "none", key: "dlgFcBorderNone", fallback: "Không có" },
  { kind: "outer", key: "dlgFcBorderOutline", fallback: "Viền ngoài" },
  { kind: "all", key: "dlgFcBorderAll", fallback: "Tất cả viền" },
  { kind: "top", key: "dlgFcBorderTop", fallback: "Viền trên" },
  { kind: "bottom", key: "dlgFcBorderBottom", fallback: "Viền dưới" },
  { kind: "left", key: "dlgFcBorderLeft", fallback: "Viền trái" },
  { kind: "right", key: "dlgFcBorderRight", fallback: "Viền phải" },
];

const ROTATIONS = [
  { value: 0, key: "dlgFcRotNone", fallback: "Không có" },
  { value: 45, key: "dlgFcRotCcw", fallback: "Ngược chiều kim đồng hồ (45°)" },
  { value: -45, key: "dlgFcRotCw", fallback: "Theo chiều kim đồng hồ (−45°)" },
  { value: 90, key: "dlgFcRotUp", fallback: "Xoay lên (90°)" },
  { value: -90, key: "dlgFcRotDown", fallback: "Xoay xuống (−90°)" },
];

export function FormatCellsDialog({
  api,
  state,
  initialTab = "number",
  onClose,
}: {
  api: SheetsApi;
  state: SheetState;
  initialTab?: FcTab;
  onClose: () => void;
}) {
  const [tab, setTab] = useState<FcTab>(initialTab);

  // number
  const startCategory = numberFormatId(state.numberFormat);
  const [pattern, setPattern] = useState(state.numberFormat);
  const [category, setCategory] = useState(startCategory);
  const [decimals, setDecimals] = useState(2);
  const [thousands, setThousands] = useState(true);
  const [symbol, setSymbol] = useState("₫");
  // alignment
  const [hAlign, setHAlign] = useState<HAlign | "general">(
    state.hAlign === "other" ? "general" : state.hAlign
  );
  const [vAlign, setVAlign] = useState<VAlign>(state.vAlign);
  const [wrap, setWrapState] = useState(state.wrap);
  const [rotation, setRotationState] = useState(0);
  // font
  const [family, setFamily] = useState(state.fontFamily);
  const [size, setSize] = useState(String(state.fontSize));
  const [bold, setBold] = useState(state.bold);
  const [italic, setItalic] = useState(state.italic);
  const [underline, setUnderline] = useState(state.underline);
  const [strike, setStrike] = useState(state.strike);
  const [fontColor, setFontColorState] = useState<string | null>(state.fontColor);
  // border
  const [borderKind, setBorderKind] = useState<BorderKind | null>(null);
  const [borderStyleId, setBorderStyleId] = useState("thin");
  const [borderColor, setBorderColor] = useState("#000000");
  // fill
  const [fill, setFillState] = useState<string | null>(state.fill);

  const chooseCategory = (id: string) => {
    setCategory(id);
    const preset = NUMBER_FORMAT_PRESETS.find((p) => p.id === id);
    if (id === "number" || id === "currency" || id === "percent") {
      setPattern(
        buildNumberPattern({
          category: id as NumberCategory,
          decimals: id === "currency" ? 0 : id === "percent" ? 2 : decimals,
          thousands,
          symbol,
        })
      );
      if (id !== "number") setDecimals(id === "currency" ? 0 : 2);
    } else if (preset) {
      setPattern(preset.pattern);
    }
  };

  const rebuild = (next: { decimals?: number; thousands?: boolean; symbol?: string }) => {
    const d = next.decimals ?? decimals;
    const th = next.thousands ?? thousands;
    const sy = next.symbol ?? symbol;
    if (category === "number" || category === "currency" || category === "percent") {
      setPattern(buildNumberPattern({ category: category as NumberCategory, decimals: d, thousands: th, symbol: sy }));
    }
  };

  const apply = () => {
    if (pattern !== state.numberFormat) setNumberFormat(api, pattern);

    if (hAlign !== "general" && hAlign !== state.hAlign) setHorizontalAlign(api, hAlign);
    if (vAlign !== state.vAlign) setVerticalAlign(api, vAlign);
    if (wrap !== state.wrap) setWrap(api, wrap);
    if (rotation !== 0) setRotation(api, rotation);

    if (family !== state.fontFamily) setFontFamily(api, family);
    const sz = Number(size.replace(",", "."));
    if (Number.isFinite(sz) && sz !== state.fontSize) setFontSize(api, sz);
    if (bold !== state.bold) toggleBold(api, state.bold);
    if (italic !== state.italic) toggleItalic(api, state.italic);
    if (underline !== state.underline) toggleUnderline(api, state.underline);
    else if (strike !== state.strike && !underline) toggleStrike(api, state.strike);
    if (fontColor !== state.fontColor) setFontColor(api, fontColor);

    if (borderKind) {
      const style = BORDER_STYLES.find((s) => s.id === borderStyleId)?.style;
      setBorders(api, borderKind, borderColor, style);
    }
    if (fill !== state.fill) setFill(api, fill);
    onClose();
  };

  const tabs: { id: FcTab; label: string }[] = [
    { id: "number", label: t("dlgFcTabNumber", "Số") },
    { id: "alignment", label: t("dlgFcTabAlignment", "Căn chỉnh") },
    { id: "font", label: t("dlgFcTabFont", "Phông chữ") },
    { id: "border", label: t("dlgFcTabBorder", "Viền") },
    { id: "fill", label: t("dlgFcTabFill", "Tô màu") },
  ];

  const swatchGrid = (value: string | null, onPick: (hex: string | null) => void) => (
    <div>
      <button type="button" className={`${btnGhost} mb-2`} onClick={() => onPick(null)}>
        {t("dlgFcNoFill", "Không tô màu")}
      </button>
      {COLOR_PALETTE.map((row, r) => (
        <div key={r} className="flex gap-1 mb-1">
          {row.map((hex) => (
            <button
              key={hex}
              type="button"
              title={hex}
              aria-label={hex}
              onClick={() => onPick(hex)}
              className={`w-6 h-6 rounded border ${value === hex ? "ring-2 ring-blue-500" : "border-slate-300"}`}
              style={{ background: hex }}
            />
          ))}
        </div>
      ))}
    </div>
  );

  return (
    <Dialog
      title={t("dlgFcTitle", "Định dạng ô")}
      width={560}
      onClose={onClose}
      footer={
        <>
          <button type="button" className={btnGhost} onClick={onClose}>
            {t("appCancel", "Hủy")}
          </button>
          <button type="button" className={btnPrimary} onClick={apply}>
            OK
          </button>
        </>
      }
    >
      <div className="flex gap-1 border-b border-workspace-border mb-3" role="tablist">
        {tabs.map((tb) => (
          <button
            key={tb.id}
            type="button"
            role="tab"
            aria-selected={tab === tb.id}
            onClick={() => setTab(tb.id)}
            className={`px-3 h-8 text-xs font-medium border-b-2 -mb-px ${
              tab === tb.id
                ? "border-workspace-primary text-workspace-primary"
                : "border-transparent text-workspace-muted hover:text-workspace-ink"
            }`}
          >
            {tb.label}
          </button>
        ))}
      </div>

      <div className="min-h-[250px]">
        {tab === "number" && (
          <div className="flex gap-4">
            <ul className="w-40 shrink-0 max-h-[250px] overflow-auto border border-workspace-border rounded-md">
              {[...NUMBER_FORMAT_PRESETS, { id: "custom", key: "dlgFcNumCustomName", fallback: "Tùy chỉnh", pattern: "" }].map((p) => (
                <li key={p.id}>
                  <button
                    type="button"
                    onClick={() => chooseCategory(p.id)}
                    className={`w-full text-left px-2 py-1.5 ${category === p.id ? "bg-blue-50 text-workspace-primary font-medium" : "hover:bg-slate-50"}`}
                  >
                    {t(p.key, p.fallback)}
                  </button>
                </li>
              ))}
            </ul>
            <div className="flex-1 space-y-3">
              {(category === "number" || category === "currency" || category === "percent") && (
                <>
                  <label className="flex items-center gap-2">
                    {t("dlgFcDecimals", "Số chữ số thập phân")}
                    <input
                      type="number"
                      min={0}
                      max={30}
                      className={`${inputCls} w-16`}
                      value={decimals}
                      onChange={(e) => {
                        const d = Number(e.target.value);
                        setDecimals(d);
                        rebuild({ decimals: d });
                      }}
                    />
                  </label>
                  {category !== "percent" && (
                    <label className="flex items-center gap-2">
                      <input
                        type="checkbox"
                        checked={thousands || category === "currency"}
                        disabled={category === "currency"}
                        onChange={(e) => {
                          setThousands(e.target.checked);
                          rebuild({ thousands: e.target.checked });
                        }}
                      />
                      {t("dlgFcThousandsSep", "Dấu phân tách hàng nghìn")}
                    </label>
                  )}
                  {category === "currency" && (
                    <label className="flex items-center gap-2">
                      {t("dlgFcCurrencySymbol", "Ký hiệu tiền tệ")}
                      <select
                        className={inputCls}
                        value={symbol}
                        onChange={(e) => {
                          setSymbol(e.target.value);
                          rebuild({ symbol: e.target.value });
                        }}
                      >
                        <option value="₫">₫ (VNĐ)</option>
                        <option value="$">$ (USD)</option>
                        <option value="€">€ (EUR)</option>
                        <option value="">{t("dlgFcSymbolNone", "Không có")}</option>
                      </select>
                    </label>
                  )}
                </>
              )}
              <label className="block">
                <span className="block mb-1 font-medium">{t("dlgFcCustomCode", "Mã định dạng")}</span>
                <input
                  className={`${inputCls} w-full font-mono`}
                  value={pattern}
                  onChange={(e) => {
                    setPattern(e.target.value);
                    setCategory(numberFormatId(e.target.value));
                  }}
                />
              </label>
              {category === "general" && (
                <p className="text-workspace-muted">{t("dlgFcGeneralNote", "")}</p>
              )}
              {category === "text" && <p className="text-workspace-muted">{t("dlgFcTextNote", "")}</p>}
            </div>
          </div>
        )}

        {tab === "alignment" && (
          <div className="grid grid-cols-2 gap-4">
            <label className="block">
              <span className="block mb-1 font-medium">{t("dlgFcHorizontal", "Căn ngang")}</span>
              <select className={`${inputCls} w-full`} value={hAlign} onChange={(e) => setHAlign(e.target.value as HAlign | "general")}>
                <option value="general">{t("dlgFcNumGeneral", "Chung")}</option>
                <option value="left">{t("dlgFcAlignLeft", "Trái")}</option>
                <option value="center">{t("dlgFcAlignCenter", "Giữa")}</option>
                <option value="right">{t("dlgFcAlignRight", "Phải")}</option>
              </select>
            </label>
            <label className="block">
              <span className="block mb-1 font-medium">{t("dlgFcVertical", "Căn dọc")}</span>
              <select className={`${inputCls} w-full`} value={vAlign} onChange={(e) => setVAlign(e.target.value as VAlign)}>
                <option value="top">{t("dlgFcAlignTop", "Trên cùng")}</option>
                <option value="middle">{t("dlgFcAlignMiddle", "Ở giữa")}</option>
                <option value="bottom">{t("dlgFcAlignBottom", "Dưới cùng")}</option>
              </select>
            </label>
            <label className="block">
              <span className="block mb-1 font-medium">{t("dlgFcOrientation", "Hướng")}</span>
              <select className={`${inputCls} w-full`} value={rotation} onChange={(e) => setRotationState(Number(e.target.value))}>
                {ROTATIONS.map((r) => (
                  <option key={r.value} value={r.value}>
                    {t(r.key, r.fallback)}
                  </option>
                ))}
              </select>
            </label>
            <label className="flex items-center gap-2 mt-6">
              <input type="checkbox" checked={wrap} onChange={(e) => setWrapState(e.target.checked)} />
              {t("dlgFcWrapText", "Tự động xuống dòng")}
            </label>
          </div>
        )}

        {tab === "font" && (
          <div className="grid grid-cols-2 gap-4">
            <label className="block">
              <span className="block mb-1 font-medium">{t("dlgFcFont", "Phông chữ")}</span>
              <select className={`${inputCls} w-full`} value={family} onChange={(e) => setFamily(e.target.value)}>
                {!FONT_FAMILIES.some((f) => f === family) && <option value={family}>{family}</option>}
                {FONT_FAMILIES.map((f) => (
                  <option key={f} value={f}>
                    {f}
                  </option>
                ))}
              </select>
            </label>
            <label className="block">
              <span className="block mb-1 font-medium">{t("dlgFcSize", "Cỡ chữ")}</span>
              <input className={`${inputCls} w-full`} value={size} onChange={(e) => setSize(e.target.value)} />
            </label>
            <div className="col-span-2 flex flex-wrap gap-4">
              {[
                [t("dlgFcBold", "Đậm"), bold, setBold],
                [t("dlgFcItalic", "Nghiêng"), italic, setItalic],
                [t("dlgFcUnderline", "Gạch chân"), underline, setUnderline],
                [t("dlgFcStrikethrough", "Gạch ngang"), strike, setStrike],
              ].map(([label, checked, set]) => (
                <label key={String(label)} className="flex items-center gap-1.5">
                  <input
                    type="checkbox"
                    checked={checked as boolean}
                    onChange={(e) => (set as (v: boolean) => void)(e.target.checked)}
                  />
                  {label as string}
                </label>
              ))}
            </div>
            <div className="col-span-2">
              <span className="block mb-1 font-medium">{t("dlgFcColor", "Màu sắc")}</span>
              {swatchGrid(fontColor, setFontColorState)}
            </div>
          </div>
        )}

        {tab === "border" && (
          <div className="space-y-3">
            <div>
              <span className="block mb-1 font-medium">{t("dlgFcBorderPresets", "Thiết lập sẵn")}</span>
              <div className="flex flex-wrap gap-2">
                {BORDER_PRESETS.map((p) => (
                  <button
                    key={p.kind}
                    type="button"
                    onClick={() => setBorderKind(p.kind)}
                    className={`${btnGhost} ${borderKind === p.kind ? "ring-2 ring-blue-500" : ""}`}
                  >
                    {t(p.key, p.fallback)}
                  </button>
                ))}
              </div>
            </div>
            <label className="flex items-center gap-2">
              {t("dlgFcBorderStyle", "Kiểu đường viền")}
              <select className={inputCls} value={borderStyleId} onChange={(e) => setBorderStyleId(e.target.value)}>
                {BORDER_STYLES.map((s) => (
                  <option key={s.id} value={s.id}>
                    {t(s.key, s.fallback)}
                  </option>
                ))}
              </select>
            </label>
            <label className="flex items-center gap-2">
              {t("dlgFcColor", "Màu sắc")}
              <input type="color" value={borderColor} onChange={(e) => setBorderColor(e.target.value)} />
            </label>
          </div>
        )}

        {tab === "fill" && (
          <div>
            <span className="block mb-2 font-medium">{t("dlgFcBackground", "Màu nền")}</span>
            {swatchGrid(fill, setFillState)}
          </div>
        )}
      </div>
    </Dialog>
  );
}

/* ----------------------------- paste special ------------------------------ */

const PASTE_SPECIAL_OPTIONS: readonly { kind: PasteKind; label: string; desc: string }[] = [
  { kind: "all", label: "Tất cả", desc: "Dán giá trị, công thức và định dạng" },
  { kind: "value", label: "Chỉ giá trị", desc: "Dán kết quả tính toán, bỏ qua công thức" },
  { kind: "formula", label: "Chỉ công thức", desc: "Giữ nguyên công thức, không đổi định dạng" },
  { kind: "format", label: "Chỉ định dạng", desc: "Sao chép phông chữ, màu sắc, viền và số" },
  { kind: "col-width", label: "Độ rộng cột", desc: "Áp dụng độ rộng cột của vùng nguồn" },
  { kind: "besides-border", label: "Tất cả trừ đường viền", desc: "Dán toàn bộ nội dung nhưng giữ viền hiện tại" },
];

export function PasteSpecialDialog({
  api,
  onClose,
  onMessage,
}: {
  api: SheetsApi;
  onClose: () => void;
  onMessage?: (message: string) => void;
}) {
  const [selected, setSelected] = useState<PasteKind>("value");

  const apply = () => {
    void paste(api, selected);
    const opt = PASTE_SPECIAL_OPTIONS.find((o) => o.kind === selected);
    if (opt) onMessage?.(`Đã dán đặc biệt: ${opt.label}`);
    onClose();
  };

  return (
    <Dialog
      title={t("appPasteSpecial", "Dán đặc biệt")}
      width={380}
      onClose={onClose}
      footer={
        <>
          <button type="button" className={btnGhost} onClick={onClose}>
            {t("appCancel", "Hủy")}
          </button>
          <button type="button" className={btnPrimary} onClick={apply}>
            OK
          </button>
        </>
      }
    >
      <div className="space-y-1.5" role="radiogroup" aria-label="Tùy chọn dán đặc biệt">
        {PASTE_SPECIAL_OPTIONS.map((opt) => (
          <label
            key={opt.kind}
            className={`flex items-start gap-2.5 p-2 rounded-lg border cursor-pointer transition-colors ${
              selected === opt.kind
                ? "border-emerald-500 bg-emerald-50/70"
                : "border-slate-200 hover:bg-slate-50"
            }`}
          >
            <input
              type="radio"
              name="vn-paste-special"
              className="mt-0.5 accent-emerald-600"
              checked={selected === opt.kind}
              onChange={() => setSelected(opt.kind)}
            />
            <span className="min-w-0">
              <span className="block font-medium text-slate-900">{opt.label}</span>
              <span className="block text-[11px] text-slate-500">{opt.desc}</span>
            </span>
          </label>
        ))}
      </div>
    </Dialog>
  );
}
