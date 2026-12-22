/**
 * Pure helpers shared by the Sheets ribbon (no Univer / DOM dependency so they
 * can be unit-tested in plain Node).
 */

export const FONT_FAMILIES = [
  "Arial",
  "Be Vietnam Pro",
  "Calibri",
  "Cambria",
  "Consolas",
  "Courier New",
  "Georgia",
  "Segoe UI",
  "Tahoma",
  "Times New Roman",
  "Verdana",
] as const;

export const FONT_SIZES = [
  8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72,
] as const;

/** Excel-style font-size ladder: next/previous preset size around `current`. */
export function stepFontSize(current: number, direction: 1 | -1): number {
  const cur = Number.isFinite(current) && current > 0 ? current : 11;
  if (direction > 0) {
    const next = FONT_SIZES.find((s) => s > cur);
    return next ?? Math.min(409, Math.floor(cur) + 10);
  }
  const lower = [...FONT_SIZES].reverse().find((s) => s < cur);
  return lower ?? Math.max(1, Math.ceil(cur) - 1);
}

export interface NumberFormatPreset {
  id: string;
  /** i18n key (falls back to `fallback`) */
  key: string;
  fallback: string;
  pattern: string;
}

export const VN_CURRENCY_PATTERN = '#,##0" ₫"';
export const PERCENT_PATTERN = "0%";
export const THOUSANDS_PATTERN = "#,##0";

export const NUMBER_FORMAT_PRESETS: NumberFormatPreset[] = [
  { id: "general", key: "dlgFcNumGeneral", fallback: "Chung", pattern: "General" },
  { id: "number", key: "dlgFcNumNumber", fallback: "Số", pattern: "#,##0.00" },
  { id: "currency", key: "dlgFcNumCurrency", fallback: "Tiền tệ", pattern: VN_CURRENCY_PATTERN },
  { id: "accounting", key: "appNumFmtAccounting", fallback: "Kế toán", pattern: '_-* #,##0_-;-* #,##0_-;_-* "-"_-;_-@_-' },
  { id: "short-date", key: "appNumFmtShortDate", fallback: "Ngày ngắn", pattern: "dd/mm/yyyy" },
  { id: "long-date", key: "appNumFmtLongDate", fallback: "Ngày dài", pattern: "dddd, dd mmmm yyyy" },
  { id: "time", key: "dlgFcNumTime", fallback: "Giờ", pattern: "hh:mm:ss" },
  { id: "percent", key: "dlgFcNumPercent", fallback: "Phần trăm", pattern: "0.00%" },
  { id: "fraction", key: "appNumFmtFraction", fallback: "Phân số", pattern: "# ?/?" },
  { id: "scientific", key: "dlgFcNumScientific", fallback: "Khoa học", pattern: "0.00E+00" },
  { id: "text", key: "dlgFcNumText", fallback: "Văn bản", pattern: "@" },
];

/** The preset id that best describes `pattern` ("custom" when none match). */
export function numberFormatId(pattern: string | null | undefined): string {
  if (!pattern || pattern === "General") return "general";
  const hit = NUMBER_FORMAT_PRESETS.find((p) => p.pattern === pattern);
  if (hit) return hit.id;
  if (/%/.test(pattern)) return "percent";
  if (/₫|\$|€|£|¥/.test(pattern)) return "currency";
  if (/[dmy]/i.test(pattern) && /[dmy]{2}/i.test(pattern)) return "short-date";
  if (pattern === "@") return "text";
  return "custom";
}

export type NumberCategory = "number" | "currency" | "percent";

/** Builds an Excel number-format code from the Format Cells controls. */
export function buildNumberPattern(opts: {
  category: NumberCategory;
  decimals: number;
  thousands: boolean;
  /** currency symbol, e.g. "₫" or "$" ("" for none) */
  symbol?: string;
}): string {
  const decimals = Math.min(30, Math.max(0, Math.floor(opts.decimals) || 0));
  const frac = decimals > 0 ? `.${"0".repeat(decimals)}` : "";
  if (opts.category === "percent") return `0${frac}%`;
  const core = `${opts.thousands || opts.category === "currency" ? "#,##0" : "0"}${frac}`;
  if (opts.category === "currency" && opts.symbol) {
    return opts.symbol === "₫" ? `${core}" ₫"` : `"${opts.symbol}"${core}`;
  }
  return core;
}

export function normalizeHex(color: string | null | undefined): string | null {
  if (!color) return null;
  const m = /^#?([0-9a-fA-F]{6})$/.exec(color.trim());
  if (m) return `#${m[1].toUpperCase()}`;
  const short = /^#?([0-9a-fA-F]{3})$/.exec(color.trim());
  if (short) {
    const [r, g, b] = short[1].split("");
    return `#${r}${r}${g}${g}${b}${b}`.toUpperCase();
  }
  return null;
}

/* ------------------------------ A1 helpers -------------------------------- */

export function columnLabel(index: number): string {
  let n = index;
  let out = "";
  do {
    out = String.fromCharCode(65 + (n % 26)) + out;
    n = Math.floor(n / 26) - 1;
  } while (n >= 0);
  return out;
}

export function columnIndex(label: string): number {
  let n = 0;
  for (const ch of label.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

const A1_RE =
  /^\$?([A-Za-z]{1,3})\$?(\d{1,7})(?::\$?([A-Za-z]{1,3})\$?(\d{1,7}))?$/;
const COLS_RE = /^\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})$/;
const ROWS_RE = /^\$?(\d{1,7}):\$?(\d{1,7})$/;

export interface CellBlock {
  startRow: number;
  endRow: number;
  startColumn: number;
  endColumn: number;
}

/** Parses "A1", "B2:D5", "A:C" or "3:7" into a 0-based block (null if invalid). */
export function parseReference(
  text: string,
  limits: { maxRows: number; maxColumns: number } = { maxRows: 1048576, maxColumns: 16384 }
): CellBlock | null {
  const raw = text.trim();
  if (!raw) return null;
  let block: CellBlock | null = null;
  let m = A1_RE.exec(raw);
  if (m) {
    const c1 = columnIndex(m[1]);
    const r1 = Number(m[2]) - 1;
    const c2 = m[3] ? columnIndex(m[3]) : c1;
    const r2 = m[4] ? Number(m[4]) - 1 : r1;
    block = {
      startRow: Math.min(r1, r2),
      endRow: Math.max(r1, r2),
      startColumn: Math.min(c1, c2),
      endColumn: Math.max(c1, c2),
    };
  } else if ((m = COLS_RE.exec(raw))) {
    const c1 = columnIndex(m[1]);
    const c2 = columnIndex(m[2]);
    block = {
      startRow: 0,
      endRow: limits.maxRows - 1,
      startColumn: Math.min(c1, c2),
      endColumn: Math.max(c1, c2),
    };
  } else if ((m = ROWS_RE.exec(raw))) {
    const r1 = Number(m[1]) - 1;
    const r2 = Number(m[2]) - 1;
    block = {
      startRow: Math.min(r1, r2),
      endRow: Math.max(r1, r2),
      startColumn: 0,
      endColumn: limits.maxColumns - 1,
    };
  }
  if (!block) return null;
  if (
    block.startRow < 0 ||
    block.startColumn < 0 ||
    block.endRow >= limits.maxRows ||
    block.endColumn >= limits.maxColumns
  ) {
    return null;
  }
  return block;
}

export function blockToA1(b: CellBlock): string {
  const a = `${columnLabel(b.startColumn)}${b.startRow + 1}`;
  if (b.startRow === b.endRow && b.startColumn === b.endColumn) return a;
  return `${a}:${columnLabel(b.endColumn)}${b.endRow + 1}`;
}

/* ------------------------------- Zoom ------------------------------------- */

export const ZOOM_MIN = 10;
export const ZOOM_MAX = 400;

export function clampZoomPercent(value: number): number {
  if (!Number.isFinite(value)) return 100;
  return Math.min(ZOOM_MAX, Math.max(ZOOM_MIN, Math.round(value)));
}

/* ------------------------------ AutoSum ----------------------------------- */

export type AutoFunction = "SUM" | "AVERAGE" | "COUNT" | "MAX" | "MIN";

export interface AutoSumPlacement {
  row: number;
  column: number;
  formula: string;
}

/**
 * Plans where Excel's AutoSum writes its formulas.
 *  - multi-row selection  → one formula per column, directly below the block;
 *  - single-row, multi-column selection → one formula right of the block;
 *  - single cell → sums the contiguous numbers above, else to the left.
 * `isNumeric(row, column)` tells whether a cell holds a number.
 */
export function planAutoSum(
  fn: AutoFunction,
  sel: CellBlock,
  isNumeric: (row: number, column: number) => boolean
): AutoSumPlacement[] {
  const rows = sel.endRow - sel.startRow + 1;
  const cols = sel.endColumn - sel.startColumn + 1;
  const out: AutoSumPlacement[] = [];
  const ref = (r1: number, c1: number, r2: number, c2: number) =>
    blockToA1({ startRow: r1, endRow: r2, startColumn: c1, endColumn: c2 });

  if (rows > 1) {
    for (let c = sel.startColumn; c <= sel.endColumn; c++) {
      out.push({
        row: sel.endRow + 1,
        column: c,
        formula: `=${fn}(${ref(sel.startRow, c, sel.endRow, c)})`,
      });
    }
    return out;
  }
  if (cols > 1) {
    out.push({
      row: sel.startRow,
      column: sel.endColumn + 1,
      formula: `=${fn}(${ref(sel.startRow, sel.startColumn, sel.startRow, sel.endColumn)})`,
    });
    return out;
  }
  // single cell: look up, then left
  let top = sel.startRow;
  while (top - 1 >= 0 && isNumeric(top - 1, sel.startColumn)) top--;
  if (top < sel.startRow) {
    out.push({
      row: sel.startRow,
      column: sel.startColumn,
      formula: `=${fn}(${ref(top, sel.startColumn, sel.startRow - 1, sel.startColumn)})`,
    });
    return out;
  }
  let left = sel.startColumn;
  while (left - 1 >= 0 && isNumeric(sel.startRow, left - 1)) left--;
  if (left < sel.startColumn) {
    out.push({
      row: sel.startRow,
      column: sel.startColumn,
      formula: `=${fn}(${ref(sel.startRow, left, sel.startRow, sel.startColumn - 1)})`,
    });
    return out;
  }
  out.push({ row: sel.startRow, column: sel.startColumn, formula: `=${fn}()` });
  return out;
}

/* ----------------------------- Cell styles -------------------------------- */

export interface CellStylePreset {
  id: string;
  key: string;
  fallback: string;
  background?: string;
  color?: string;
  bold?: boolean;
  fontSize?: number;
}

export const CELL_STYLE_PRESETS: CellStylePreset[] = [
  { id: "good", key: "appStyleGood", fallback: "Tốt", background: "#C6EFCE", color: "#006100" },
  { id: "bad", key: "appStyleBad", fallback: "Xấu", background: "#FFC7CE", color: "#9C0006" },
  { id: "neutral", key: "appStyleNeutral", fallback: "Trung lập", background: "#FFEB9C", color: "#9C5700" },
  { id: "input", key: "appStyleInput", fallback: "Nhập liệu", background: "#FFCC99", color: "#3F3F76" },
  { id: "output", key: "appStyleOutput", fallback: "Kết quả", background: "#F2F2F2", color: "#3F3F3F", bold: true },
  { id: "calculation", key: "appStyleCalculation", fallback: "Tính toán", background: "#F2F2F2", color: "#FA7D00", bold: true },
  { id: "warning", key: "appStyleWarningText", fallback: "Cảnh báo", color: "#FF0000" },
  { id: "title", key: "appTitle", fallback: "Tiêu đề", color: "#1F3864", bold: true, fontSize: 18 },
  { id: "heading-1", key: "appStyleHeading1", fallback: "Đề mục 1", color: "#1F3864", bold: true, fontSize: 15 },
  { id: "heading-2", key: "appStyleHeading2", fallback: "Đề mục 2", color: "#1F3864", bold: true, fontSize: 13 },
  { id: "total", key: "appStyleTotal", fallback: "Tổng", background: "#DDEBF7", color: "#000000", bold: true },
  { id: "accent1", key: "appStyleAccent1", fallback: "Nhấn 1", background: "#4472C4", color: "#FFFFFF", bold: true },
];

/** Standard 10-column palette used by the colour pickers (6 rows). */
export const COLOR_PALETTE: string[][] = [
  ["#FFFFFF", "#000000", "#E7E6E6", "#44546A", "#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47"],
  ["#F2F2F2", "#7F7F7F", "#D0CECE", "#D6DCE5", "#D9E2F3", "#FBE5D6", "#EDEDED", "#FFF2CC", "#DEEBF7", "#E2F0D9"],
  ["#D9D9D9", "#595959", "#AEAAAA", "#ADB9CA", "#B4C7E7", "#F8CBAD", "#DBDBDB", "#FFE699", "#BDD7EE", "#C5E0B4"],
  ["#BFBFBF", "#404040", "#757171", "#8497B0", "#8FAADC", "#F4B183", "#C9C9C9", "#FFD966", "#9DC3E6", "#A9D18E"],
  ["#A6A6A6", "#262626", "#3A3838", "#333F50", "#2F5597", "#C55A11", "#7B7B7B", "#BF9000", "#2E75B6", "#548235"],
  ["#C00000", "#FF0000", "#FFC000", "#FFFF00", "#92D050", "#00B050", "#00B0F0", "#0070C0", "#002060", "#7030A0"],
];

/* --------------------------- Selection Stats ------------------------------ */

export interface SelectionStats {
  count: number;
  numericCount: number;
  sum: number;
  average: number;
  min: number;
  max: number;
}

export const EMPTY_SELECTION_STATS: SelectionStats = {
  count: 0,
  numericCount: 0,
  sum: 0,
  average: 0,
  min: 0,
  max: 0,
};

/** Computes Excel-style status bar statistics for a flattened list of cell values. */
export function computeSelectionStats(values: unknown[]): SelectionStats {
  let count = 0;
  let numericCount = 0;
  let sum = 0;
  let min = Infinity;
  let max = -Infinity;

  for (const v of values) {
    if (v === null || v === undefined || v === "") continue;
    count++;
    if (typeof v === "number" && Number.isFinite(v)) {
      numericCount++;
      sum += v;
      if (v < min) min = v;
      if (v > max) max = v;
    }
  }

  if (numericCount === 0) {
    return { count, numericCount: 0, sum: 0, average: 0, min: 0, max: 0 };
  }

  return {
    count,
    numericCount,
    sum,
    average: sum / numericCount,
    min,
    max,
  };
}

/* ----------------------------- Sheet Themes ------------------------------- */

export interface SheetThemePreset {
  id: string;
  label: string;
  fontFamily: string;
  headerBg: string;
  headerFg: string;
  accentBg: string;
}

export const SHEET_THEMES: SheetThemePreset[] = [
  {
    id: "office",
    label: "Office (Xanh lam)",
    fontFamily: "Calibri",
    headerBg: "#4472C4",
    headerFg: "#FFFFFF",
    accentBg: "#D9E2F3",
  },
  {
    id: "emerald",
    label: "Bảng tính (Xanh lá)",
    fontFamily: "Be Vietnam Pro",
    headerBg: "#107C41",
    headerFg: "#FFFFFF",
    accentBg: "#DCFCE7",
  },
  {
    id: "classic",
    label: "Cổ điển (Xanh đậm)",
    fontFamily: "Times New Roman",
    headerBg: "#1F3864",
    headerFg: "#FFFFFF",
    accentBg: "#E2E8F0",
  },
  {
    id: "slate",
    label: "Tối giản (Xám chì)",
    fontFamily: "Arial",
    headerBg: "#334155",
    headerFg: "#FFFFFF",
    accentBg: "#F1F5F9",
  },
  {
    id: "warm",
    label: "Ấm áp (Cam đất)",
    fontFamily: "Segoe UI",
    headerBg: "#C55A11",
    headerFg: "#FFFFFF",
    accentBg: "#FBE5D6",
  },
];

/* -------------------------- Function Categories --------------------------- */

export interface FunctionCategory {
  id: string;
  label: string;
  functions: readonly string[];
}

export const FUNCTION_CATEGORIES: readonly FunctionCategory[] = [
  {
    id: "financial",
    label: "Tài chính",
    functions: ["PMT", "FV", "PV", "NPV", "IRR", "RATE"],
  },
  {
    id: "logical",
    label: "Logic",
    functions: ["IF", "AND", "OR", "NOT", "IFERROR", "IFS"],
  },
  {
    id: "text",
    label: "Văn bản",
    functions: ["CONCAT", "LEFT", "RIGHT", "MID", "LEN", "TRIM", "UPPER", "LOWER"],
  },
  {
    id: "datetime",
    label: "Ngày & Giờ",
    functions: ["TODAY", "NOW", "DATE", "YEAR", "MONTH", "DAY", "DATEDIF"],
  },
  {
    id: "lookup",
    label: "Tra cứu",
    functions: ["VLOOKUP", "HLOOKUP", "INDEX", "MATCH", "XLOOKUP", "CHOOSE"],
  },
  {
    id: "math",
    label: "Toán học",
    functions: ["SUM", "SUMIF", "SUMIFS", "ROUND", "ABS", "INT", "MOD", "COUNTIF"],
  },
];
