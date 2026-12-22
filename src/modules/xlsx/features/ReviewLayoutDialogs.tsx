import { useMemo, useRef, useState } from "react";
import { Printer, X } from "lucide-react";
import { Dialog, btnGhost, btnPrimary, inputCls } from "@/modules/xlsx/ribbon/dialogs";
import { columnLabel } from "@/modules/xlsx/ribbon/ribbonUtils";
import { getCtx, type SheetsApi } from "@/modules/xlsx/ribbon/sheetCommands";
import {
  clearOutline,
  outlineMaxLevel,
  type SheetOutlineState,
} from "@/modules/xlsx/features/outlineModel";
import {
  MARGIN_PRESETS_PT,
  PAPER_SIZES_PT,
  buildPrintHtml,
  expandHeaderFooterCodes,
  extractPrintableGrid,
  paginateSheet,
  type HeaderFooterParts,
  type MarginPreset,
  type PageOrientation,
  type PageSetupConfig,
  type PaperSizeId,
} from "@/modules/xlsx/features/printEngine";
import {
  DEFAULT_SHEET_PROTECTION_ALLOW,
  SHEET_PROTECTION_PERMISSIONS,
  protectActiveSheet,
  unprotectActiveSheet,
  type SheetProtectionAllow,
  type SheetProtectionPermission,
} from "@/modules/xlsx/features/sheetProtection";

/* ----------------------------- Protect Sheet ------------------------------ */

const PERMISSION_LABELS: Record<SheetProtectionPermission, string> = {
  selectLockedCells: "Chọn ô bị khóa",
  selectUnlockedCells: "Chọn ô không khóa",
  formatCells: "Định dạng ô",
  formatColumns: "Định dạng cột",
  formatRows: "Định dạng hàng",
  insertColumns: "Chèn cột",
  insertRows: "Chèn hàng",
  insertHyperlinks: "Chèn liên kết",
  deleteColumns: "Xóa cột",
  deleteRows: "Xóa hàng",
  sort: "Sắp xếp dữ liệu",
  autoFilter: "Sử dụng bộ lọc tự động",
  pivotTables: "Sử dụng Pivot Table",
  objects: "Chỉnh sửa đối tượng/ảnh",
  scenarios: "Chỉnh sửa kịch bản",
};

export function ProtectSheetDialog({
  api,
  mode,
  onDone,
  onClose,
}: {
  api: SheetsApi;
  mode: "protect" | "unprotect";
  onDone: (message: string) => void;
  onClose: () => void;
}) {
  const [password, setPassword] = useState("");
  const [confirm, setConfirm] = useState("");
  const [allow, setAllow] = useState<SheetProtectionAllow>(DEFAULT_SHEET_PROTECTION_ALLOW);
  const [error, setError] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);

  const apply = async () => {
    if (busy) return;
    if (mode === "protect" && password !== confirm) {
      setError("Mật khẩu xác nhận không khớp.");
      return;
    }
    setBusy(true);
    setError(null);
    try {
      const failure =
        mode === "protect"
          ? await protectActiveSheet(api, { password: password || null, allow })
          : await unprotectActiveSheet(api, password);
      if (failure) {
        setError(failure);
      } else {
        onDone(
          mode === "protect"
            ? "Đã bật bảo vệ trang tính."
            : "Đã gỡ bảo vệ trang tính."
        );
        onClose();
      }
    } finally {
      setBusy(false);
    }
  };

  return (
    <Dialog
      title={mode === "protect" ? "Bảo vệ trang tính" : "Bỏ bảo vệ trang tính"}
      width={440}
      onClose={onClose}
      footer={
        <>
          <button type="button" className={btnGhost} disabled={busy} onClick={onClose}>
            Hủy
          </button>
          <button type="button" className={btnPrimary} disabled={busy} onClick={() => void apply()}>
            {mode === "protect" ? "Bảo vệ" : "Mở khóa"}
          </button>
        </>
      }
    >
      <div className="space-y-3">
        <div className="grid grid-cols-2 gap-3">
          <label className={mode === "protect" ? "block" : "block col-span-2"}>
            <span className="block mb-1 font-medium">
              {mode === "protect" ? "Mật khẩu (tùy chọn)" : "Nhập mật khẩu mở khóa"}
            </span>
            <input
              autoFocus
              type="password"
              className={`${inputCls} w-full`}
              value={password}
              onChange={(e) => setPassword(e.target.value)}
              onKeyDown={(e) => e.key === "Enter" && void apply()}
            />
          </label>
          {mode === "protect" && (
            <label className="block">
              <span className="block mb-1 font-medium">Xác nhận mật khẩu</span>
              <input
                type="password"
                className={`${inputCls} w-full`}
                value={confirm}
                onChange={(e) => setConfirm(e.target.value)}
                onKeyDown={(e) => e.key === "Enter" && void apply()}
              />
            </label>
          )}
        </div>

        {mode === "protect" && (
          <div>
            <span className="block mb-1.5 font-medium text-slate-700">
              Cho phép người dùng thực hiện:
            </span>
            <div className="border border-slate-200 rounded-lg p-2.5 max-h-[190px] overflow-y-auto grid grid-cols-2 gap-1.5">
              {SHEET_PROTECTION_PERMISSIONS.map((perm) => (
                <label key={perm} className="flex items-center gap-1.5 text-[11.5px] cursor-pointer">
                  <input
                    type="checkbox"
                    checked={allow[perm]}
                    onChange={(e) => setAllow((prev) => ({ ...prev, [perm]: e.target.checked }))}
                  />
                  <span>{PERMISSION_LABELS[perm]}</span>
                </label>
              ))}
            </div>
          </div>
        )}
      </div>
      {error && (
        <p className="mt-2 text-red-600" role="alert">
          {error}
        </p>
      )}
    </Dialog>
  );
}

/* ----------------------------- Header & Footer ---------------------------- */

type SectionKey =
  | "header-left"
  | "header-center"
  | "header-right"
  | "footer-left"
  | "footer-center"
  | "footer-right";

const HF_SECTIONS: readonly { key: SectionKey; label: string }[] = [
  { key: "header-left", label: "Đầu trang (Trái)" },
  { key: "header-center", label: "Đầu trang (Giữa)" },
  { key: "header-right", label: "Đầu trang (Phải)" },
  { key: "footer-left", label: "Chân trang (Trái)" },
  { key: "footer-center", label: "Chân trang (Giữa)" },
  { key: "footer-right", label: "Chân trang (Phải)" },
];

const HF_CODES: readonly { code: string; label: string }[] = [
  { code: "&P", label: "Số trang" },
  { code: "&N", label: "Tổng trang" },
  { code: "&D", label: "Ngày" },
  { code: "&T", label: "Giờ" },
  { code: "&F", label: "Tên tệp" },
  { code: "&A", label: "Tên sheet" },
];

function toParts(left: string, center: string, right: string): HeaderFooterParts | null {
  if (!left && !center && !right) return null;
  return {
    ...(left ? { left } : {}),
    ...(center ? { center } : {}),
    ...(right ? { right } : {}),
  };
}

export function HeaderFooterDialog({
  initialHeader,
  initialFooter,
  onApply,
  onClose,
}: {
  initialHeader: HeaderFooterParts | null;
  initialFooter: HeaderFooterParts | null;
  onApply: (header: HeaderFooterParts | null, footer: HeaderFooterParts | null) => void;
  onClose: () => void;
}) {
  const [values, setValues] = useState<Record<SectionKey, string>>({
    "header-left": initialHeader?.left ?? "",
    "header-center": initialHeader?.center ?? "",
    "header-right": initialHeader?.right ?? "",
    "footer-left": initialFooter?.left ?? "",
    "footer-center": initialFooter?.center ?? "",
    "footer-right": initialFooter?.right ?? "",
  });
  const focusedKey = useRef<SectionKey>("header-center");
  const inputs = useRef(new Map<SectionKey, HTMLInputElement>());

  const insertCode = (code: string) => {
    const key = focusedKey.current;
    const el = inputs.current.get(key);
    const val = values[key];
    const start = el?.selectionStart ?? val.length;
    const end = el?.selectionEnd ?? val.length;
    setValues((prev) => ({ ...prev, [key]: val.slice(0, start) + code + val.slice(end) }));
    requestAnimationFrame(() => {
      el?.focus();
      el?.setSelectionRange(start + code.length, start + code.length);
    });
  };

  return (
    <Dialog
      title="Đầu trang & Chân trang"
      width={600}
      onClose={onClose}
      footer={
        <>
          <button type="button" className={btnGhost} onClick={onClose}>
            Hủy
          </button>
          <button
            type="button"
            className={btnPrimary}
            onClick={() => {
              onApply(
                toParts(values["header-left"], values["header-center"], values["header-right"]),
                toParts(values["footer-left"], values["footer-center"], values["footer-right"])
              );
              onClose();
            }}
          >
            Áp dụng
          </button>
        </>
      }
    >
      <div className="grid grid-cols-3 gap-2.5 mb-3">
        {HF_SECTIONS.map((s) => (
          <label key={s.key} className="block">
            <span className="block mb-1 font-medium text-[11px] text-slate-600">{s.label}</span>
            <input
              ref={(el) => {
                if (el) inputs.current.set(s.key, el);
                else inputs.current.delete(s.key);
              }}
              className={`${inputCls} w-full`}
              value={values[s.key]}
              onFocus={() => {
                focusedKey.current = s.key;
              }}
              onChange={(e) => setValues((prev) => ({ ...prev, [s.key]: e.target.value }))}
            />
          </label>
        ))}
      </div>

      <div className="flex flex-wrap gap-1.5 mb-2">
        {HF_CODES.map((c) => (
          <button
            key={c.code}
            type="button"
            className="h-7 px-2.5 rounded border border-slate-200 bg-slate-50 hover:bg-slate-100 text-[11px] font-medium"
            onMouseDown={(e) => e.preventDefault()}
            onClick={() => insertCode(c.code)}
          >
            {c.label} <span className="font-mono text-emerald-700">{c.code}</span>
          </button>
        ))}
      </div>
      <p className="text-[11px] text-slate-500">
        Nhấp vào ô đầu/chân trang rồi bấm nút mã phía trên để chèn tự động khi xem Bố trí trang và khi In.
      </p>
    </Dialog>
  );
}

/* ------------------------------ Print Dialog ------------------------------ */

export function PrintDialog({
  api,
  fileName,
  setup,
  onSetupChange,
  onOpenHeaderFooter,
  onClose,
}: {
  api: SheetsApi;
  fileName: string;
  setup: PageSetupConfig;
  onSetupChange: (next: PageSetupConfig) => void;
  onOpenHeaderFooter: () => void;
  onClose: () => void;
}) {
  const iframeRef = useRef<HTMLIFrameElement | null>(null);
  const sheetName = useMemo(() => getCtx(api)?.ws.getSheetName() ?? "Trang tính", [api]);
  const grid = useMemo(() => extractPrintableGrid(api), [api]);
  const { pages, scale } = useMemo(() => paginateSheet(grid, setup), [grid, setup]);
  const html = useMemo(
    () => buildPrintHtml(grid, setup, { fileName, sheetName }),
    [grid, setup, fileName, sheetName]
  );

  const handlePrint = () => {
    const win = iframeRef.current?.contentWindow;
    if (!win) {
      window.print();
      return;
    }
    win.focus();
    win.print();
  };

  return (
    <div
      className="fixed inset-0 z-[60] flex items-center justify-center bg-slate-900/45 p-4"
      role="dialog"
      aria-modal="true"
      aria-label="Thiết lập & In bảng tính"
      onMouseDown={onClose}
    >
      <div
        className="w-[960px] max-w-full h-[84vh] rounded-xl bg-white border border-slate-200 shadow-2xl flex flex-col overflow-hidden"
        onMouseDown={(e) => e.stopPropagation()}
      >
        <div className="flex items-center justify-between px-4 py-2.5 border-b border-slate-200 bg-slate-50">
          <div className="flex items-center gap-2">
            <Printer className="w-4 h-4 text-emerald-700" />
            <h3 className="text-sm font-semibold text-slate-900">Thiết lập trang & Xem trước khi In</h3>
            <span className="px-2 py-0.5 rounded bg-emerald-50 border border-emerald-200 text-emerald-700 text-[11px] font-medium">
              {Math.max(1, pages.length)} trang · Tỷ lệ {Math.round(scale * 100)}%
            </span>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Đóng"
            className="p-1 rounded hover:bg-slate-200 text-slate-500"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="flex-1 flex min-h-0">
          {/* Settings sidebar */}
          <div className="w-64 shrink-0 border-r border-slate-200 p-3.5 space-y-3 overflow-y-auto text-xs bg-white">
            <label className="block">
              <span className="block mb-1 font-medium">Khổ giấy</span>
              <select
                className={`${inputCls} w-full`}
                value={setup.paperSize}
                onChange={(e) =>
                  onSetupChange({ ...setup, paperSize: e.target.value as PaperSizeId })
                }
              >
                {(Object.keys(PAPER_SIZES_PT) as PaperSizeId[]).map((p) => (
                  <option key={p} value={p}>
                    {p}
                  </option>
                ))}
              </select>
            </label>

            <label className="block">
              <span className="block mb-1 font-medium">Hướng giấy</span>
              <select
                className={`${inputCls} w-full`}
                value={setup.orientation}
                onChange={(e) =>
                  onSetupChange({ ...setup, orientation: e.target.value as PageOrientation })
                }
              >
                <option value="portrait">Dọc (Portrait)</option>
                <option value="landscape">Ngang (Landscape)</option>
              </select>
            </label>

            <label className="block">
              <span className="block mb-1 font-medium">Lề trang</span>
              <select
                className={`${inputCls} w-full`}
                value={setup.margins}
                onChange={(e) =>
                  onSetupChange({ ...setup, margins: e.target.value as MarginPreset })
                }
              >
                {(Object.keys(MARGIN_PRESETS_PT) as MarginPreset[]).map((m) => (
                  <option key={m} value={m}>
                    {MARGIN_PRESETS_PT[m].label}
                  </option>
                ))}
              </select>
            </label>

            <label className="block">
              <span className="block mb-1 font-medium">Thu phóng khi in</span>
              <select
                className={`${inputCls} w-full`}
                value={setup.scaleMode}
                onChange={(e) =>
                  onSetupChange({
                    ...setup,
                    scaleMode: e.target.value as PageSetupConfig["scaleMode"],
                  })
                }
              >
                <option value="actual">Kích thước thật (100%)</option>
                <option value="fit-width">Vừa 1 trang chiều ngang</option>
                <option value="fit-page">Vừa gọn trong 1 trang</option>
                <option value="custom">Tỷ lệ tùy chỉnh</option>
              </select>
            </label>

            {setup.scaleMode === "custom" && (
              <label className="flex items-center gap-2">
                <span>Tỷ lệ:</span>
                <input
                  type="number"
                  min={10}
                  max={200}
                  className={`${inputCls} w-20`}
                  value={setup.customScalePercent}
                  onChange={(e) =>
                    onSetupChange({
                      ...setup,
                      customScalePercent: Math.max(10, Math.min(200, Number(e.target.value) || 100)),
                    })
                  }
                />
                <span>%</span>
              </label>
            )}

            <div className="pt-1 space-y-1.5 border-t border-slate-100">
              <label className="flex items-center gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={setup.showGridlines}
                  onChange={(e) => onSetupChange({ ...setup, showGridlines: e.target.checked })}
                />
                In đường lưới bảng
              </label>
              <label className="flex items-center gap-2 cursor-pointer">
                <input
                  type="checkbox"
                  checked={setup.showHeadings}
                  onChange={(e) => onSetupChange({ ...setup, showHeadings: e.target.checked })}
                />
                In tiêu đề cột/hàng (A, B, 1, 2)
              </label>
            </div>

            <button
              type="button"
              className={`${btnGhost} w-full`}
              onClick={onOpenHeaderFooter}
            >
              Đầu trang & Chân trang…
            </button>
          </div>

          {/* Live preview */}
          <div className="flex-1 bg-slate-200/80 p-3 min-w-0 flex flex-col">
            <iframe
              ref={iframeRef}
              title="Xem trước trang in"
              srcDoc={html}
              className="w-full h-full bg-white rounded-md shadow-md border border-slate-300"
            />
          </div>
        </div>

        <div className="flex items-center justify-end gap-2 px-4 py-2.5 border-t border-slate-200 bg-slate-50">
          <button type="button" className={btnGhost} onClick={onClose}>
            Đóng
          </button>
          <button
            type="button"
            className={`${btnPrimary} inline-flex items-center gap-1.5 bg-emerald-700 hover:bg-emerald-800`}
            onClick={handlePrint}
          >
            <Printer className="w-3.5 h-3.5" />
            In ngay
          </button>
        </div>
      </div>
    </div>
  );
}

/* ---------------------------- Page Layout View ---------------------------- */

export function PageLayoutView({
  api,
  fileName,
  setup,
  onOpenHeaderFooter,
  onOpenPrint,
  onExit,
}: {
  api: SheetsApi;
  fileName: string;
  setup: PageSetupConfig;
  onOpenHeaderFooter: () => void;
  onOpenPrint: () => void;
  onExit: () => void;
}) {
  const sheetName = useMemo(() => getCtx(api)?.ws.getSheetName() ?? "Trang tính", [api]);
  const grid = useMemo(() => extractPrintableGrid(api), [api]);
  const { pages, scale } = useMemo(() => paginateSheet(grid, setup), [grid, setup]);
  const paper = PAPER_SIZES_PT[setup.paperSize];
  const m = MARGIN_PRESETS_PT[setup.margins];
  const pageW = setup.orientation === "landscape" ? paper.heightPt : paper.widthPt;
  const pageH = setup.orientation === "landscape" ? paper.widthPt : paper.heightPt;
  const now = new Date();
  const total = Math.max(1, pages.length);

  return (
    <div className="flex-1 flex flex-col min-h-0 bg-slate-200/75 overflow-hidden">
      <div className="h-9 shrink-0 bg-white border-b border-slate-200 px-3 flex items-center justify-between gap-3 text-xs">
        <div className="flex items-center gap-2 text-slate-700">
          <span className="font-semibold text-emerald-700">Chế độ Bố trí trang</span>
          <span>·</span>
          <span>
            {setup.paperSize} ({setup.orientation === "landscape" ? "Ngang" : "Dọc"})
          </span>
          <span>·</span>
          <span>{total} trang</span>
          <span>·</span>
          <span>Tỷ lệ {Math.round(scale * 100)}%</span>
        </div>
        <div className="flex items-center gap-2">
          <button type="button" className={`${btnGhost} h-7 px-2.5 text-[11.5px]`} onClick={onOpenHeaderFooter}>
            Đầu / Chân trang…
          </button>
          <button type="button" className={`${btnGhost} h-7 px-2.5 text-[11.5px]`} onClick={onOpenPrint}>
            In…
          </button>
          <button type="button" className={`${btnPrimary} h-7 px-2.5 text-[11.5px] bg-emerald-700`} onClick={onExit}>
            Về chế độ Thường
          </button>
        </div>
      </div>

      <div className="flex-1 overflow-auto p-6 flex flex-col items-center gap-6">
        {pages.length === 0 ? (
          <div
            style={{ width: `${pageW}pt`, minHeight: `${pageH * 0.6}pt`, padding: `${m.top}pt ${m.right}pt ${m.bottom}pt ${m.left}pt` }}
            className="bg-white shadow-lg border border-slate-300 flex items-center justify-center text-slate-400 text-sm"
          >
            Trang tính hiện đang trống.
          </div>
        ) : (
          pages.map((pg, idx) => {
            const fields = { page: idx + 1, total, date: now, fileName, sheetName };
            const colIndices = Array.from(
              { length: pg.colEnd - pg.colStart + 1 },
              (_, i) => pg.colStart + i
            );
            return (
              <div
                key={idx}
                style={{
                  width: `${pageW}pt`,
                  minHeight: `${pageH * 0.75}pt`,
                  padding: `${m.top}pt ${m.right}pt ${m.bottom}pt ${m.left}pt`,
                }}
                className="bg-white shadow-lg border border-slate-300 flex flex-col justify-between shrink-0"
              >
                <div>
                  <button
                    type="button"
                    onClick={onOpenHeaderFooter}
                    className="w-full flex items-center justify-between text-[8.5pt] text-slate-500 border-b border-dashed border-slate-200 pb-1 mb-2 hover:bg-emerald-50/60 transition-colors"
                    title="Bấm để chỉnh đầu trang"
                  >
                    <span>{expandHeaderFooterCodes(setup.header?.left ?? "", fields)}</span>
                    <span>
                      {setup.header?.center
                        ? expandHeaderFooterCodes(setup.header.center, fields)
                        : "Bấm để thêm đầu trang"}
                    </span>
                    <span>{expandHeaderFooterCodes(setup.header?.right ?? "", fields)}</span>
                  </button>

                  <div style={{ transform: `scale(${scale})`, transformOrigin: "top left" }}>
                    <table className="border-collapse table-fixed text-[9.5pt]">
                      {setup.showHeadings && (
                        <thead>
                          <tr>
                            <th className="w-[26pt] border border-slate-300 bg-slate-100 text-[8pt] text-slate-500" />
                            {colIndices.map((c) => (
                              <th
                                key={c}
                                style={{ width: `${grid.colWidthsPt[c] ?? 64}pt` }}
                                className="border border-slate-300 bg-slate-100 text-[8pt] text-slate-600 font-semibold"
                              >
                                {columnLabel(c)}
                              </th>
                            ))}
                          </tr>
                        </thead>
                      )}
                      <tbody>
                        {Array.from({ length: pg.rowEnd - pg.rowStart + 1 }, (_, ri) => pg.rowStart + ri).map((r) => (
                          <tr key={r} style={{ height: `${grid.rowHeightsPt[r] ?? 18}pt` }}>
                            {setup.showHeadings && (
                              <th className="border border-slate-300 bg-slate-100 text-[8pt] text-slate-500 font-semibold">
                                {r + 1}
                              </th>
                            )}
                            {colIndices.map((c) => {
                              const cell = grid.cells[r]?.[c];
                              if (!cell || cell.hiddenByMerge) return null;
                              return (
                                <td
                                  key={c}
                                  rowSpan={cell.rowSpan}
                                  colSpan={cell.colSpan}
                                  style={{
                                    width: `${grid.colWidthsPt[c] ?? 64}pt`,
                                    fontWeight: cell.bold ? 700 : undefined,
                                    fontStyle: cell.italic ? "italic" : undefined,
                                    background: cell.bg,
                                    color: cell.fg,
                                    textAlign: cell.align,
                                  }}
                                  className={`px-1 truncate ${setup.showGridlines ? "border border-slate-300" : ""}`}
                                >
                                  {cell.text}
                                </td>
                              );
                            })}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>

                <button
                  type="button"
                  onClick={onOpenHeaderFooter}
                  className="w-full flex items-center justify-between text-[8.5pt] text-slate-500 border-t border-dashed border-slate-200 pt-1 mt-3 hover:bg-emerald-50/60 transition-colors"
                  title="Bấm để chỉnh chân trang"
                >
                  <span>{expandHeaderFooterCodes(setup.footer?.left ?? "", fields)}</span>
                  <span>
                    {setup.footer?.center
                      ? expandHeaderFooterCodes(setup.footer.center, fields)
                      : "Bấm để thêm chân trang"}
                  </span>
                  <span>{expandHeaderFooterCodes(setup.footer?.right ?? "", fields)}</span>
                </button>
              </div>
            );
          })
        )}
      </div>
    </div>
  );
}

/* ----------------------------- Outline Toolbar ---------------------------- */

export function OutlineToolbar({
  api,
  state,
  onApplyLevel,
  onCleared,
}: {
  api: SheetsApi;
  state: SheetOutlineState;
  onApplyLevel: (axis: "row" | "col", level: number) => void;
  onCleared: () => void;
}) {
  const rowLevels = outlineMaxLevel(state.rows);
  const colLevels = outlineMaxLevel(state.cols);
  if (rowLevels === 0 && colLevels === 0) return null;

  return (
    <div className="vn-xr-outline-bar no-print">
      <span className="font-semibold text-slate-600">Dàn bài:</span>
      {rowLevels > 0 && (
        <div className="flex items-center gap-1">
          <span className="text-slate-500">Hàng</span>
          {Array.from({ length: rowLevels + 1 }, (_, i) => i + 1).map((lv) => (
            <button
              key={`r-${lv}`}
              type="button"
              className="vn-xr-outline-btn"
              title={lv === rowLevels + 1 ? "Hiện tất cả hàng" : `Thu gọn tới cấp ${lv}`}
              onClick={() => onApplyLevel("row", lv)}
            >
              {lv}
            </button>
          ))}
        </div>
      )}
      {colLevels > 0 && (
        <div className="flex items-center gap-1 ml-2">
          <span className="text-slate-500">Cột</span>
          {Array.from({ length: colLevels + 1 }, (_, i) => i + 1).map((lv) => (
            <button
              key={`c-${lv}`}
              type="button"
              className="vn-xr-outline-btn"
              title={lv === colLevels + 1 ? "Hiện tất cả cột" : `Thu gọn tới cấp ${lv}`}
              onClick={() => onApplyLevel("col", lv)}
            >
              {lv}
            </button>
          ))}
        </div>
      )}
      <button
        type="button"
        className="ml-auto text-[11px] text-red-600 hover:underline"
        onClick={() => {
          clearOutline(api, state);
          onCleared();
        }}
      >
        Xóa dàn bài
      </button>
    </div>
  );
}
