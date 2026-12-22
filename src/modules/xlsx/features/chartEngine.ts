/// Pure chart data parsing & recommendation heuristics ported from GenOffice
/// `chart-recommend.ts` (Apache-2.0, zero AI, 100% offline).

import { parseReference } from "@/modules/xlsx/ribbon/ribbonUtils";
import { getCtx, type SheetsApi } from "@/modules/xlsx/ribbon/sheetCommands";

export type ChartKind =
  | "column"
  | "bar"
  | "line"
  | "area"
  | "pie"
  | "doughnut"
  | "scatter"
  | "radar"
  | "combo";

export type RecommendReason =
  | "time"
  | "proportion"
  | "correlation"
  | "comparison"
  | "manyPoints"
  | "longLabels"
  | "mixedScales";

export interface ChartSeriesData {
  readonly name: string;
  readonly values: number[];
}

export interface ParsedChartData {
  readonly categories: string[];
  readonly series: ChartSeriesData[];
  readonly hasCategoryColumn: boolean;
}

export interface ChartRecommendations {
  readonly parsed: ParsedChartData;
  readonly items: { kind: ChartKind; reason: RecommendReason }[];
}

export interface ChartPalette {
  readonly id: string;
  readonly label: string;
  readonly colors: readonly string[];
}

export const CHART_PALETTES: readonly ChartPalette[] = [
  {
    id: "office",
    label: "Office (Xanh lam)",
    colors: ["#4472C4", "#ED7D31", "#A5A5A5", "#FFC000", "#5B9BD5", "#70AD47"],
  },
  {
    id: "emerald",
    label: "Bảng tính (Xanh lá)",
    colors: ["#107C41", "#22C55E", "#0EA5E9", "#F59E0B", "#6366F1", "#EC4899"],
  },
  {
    id: "classic",
    label: "Cổ điển (Xanh đậm)",
    colors: ["#1F3864", "#2E75B6", "#C55A11", "#7F7F7F", "#BF9000", "#548235"],
  },
  {
    id: "contrast",
    label: "Tương phản cao",
    colors: ["#DC2626", "#2563EB", "#16A34A", "#D97706", "#7C3AED", "#0891B2"],
  },
];

export interface WorkbookChartItem {
  id: string;
  sheetId: string;
  kind: ChartKind;
  title: string;
  sourceRange: string;
  paletteId: string;
  legendPos: "bottom" | "top" | "right" | "none";
  showLabels: boolean;
  showGridlines: boolean;
  x: number;
  y: number;
  width: number;
  height: number;
}

export const CHART_KIND_LABELS: Record<ChartKind, string> = {
  column: "Cột đứng",
  bar: "Thanh ngang",
  line: "Đường",
  area: "Miền",
  pie: "Tròn",
  doughnut: "Vành khuyên",
  scatter: "Phân tán",
  radar: "Mạng nhện",
  combo: "Kết hợp (Cột + Đường)",
};

export const RECOMMEND_REASON_LABELS: Record<RecommendReason, string> = {
  time: "Phù hợp xu hướng theo thời gian",
  proportion: "Thể hiện tỷ trọng thành phần",
  correlation: "So sánh tương quan 2 biến số",
  comparison: "So sánh giữa các nhóm danh mục",
  manyPoints: "Hiển thị rõ khi có nhiều điểm dữ liệu",
  longLabels: "Nhãn dài — nằm ngang dễ đọc hơn",
  mixedScales: "Hai chuỗi có biên độ giá trị lệch nhau",
};

function toFiniteNumber(v: unknown): number | null {
  if (typeof v === "number" && Number.isFinite(v)) return v;
  if (typeof v === "string") {
    const cleaned = v.trim().replaceAll(",", "").replace(/[₫$€%]/g, "");
    if (cleaned === "") return null;
    const n = Number(cleaned);
    if (Number.isFinite(n)) return n;
  }
  return null;
}

export function parseChartData(
  grid: readonly (readonly unknown[])[],
  opts?: { numericCategoryColumn?: boolean }
): ParsedChartData | null {
  const nonEmpty = grid.filter((row) =>
    row.some((v) => v !== null && v !== undefined && String(v).trim() !== "")
  );
  if (nonEmpty.length < 2) return null;
  const colCount = Math.max(...nonEmpty.map((r) => r.length));
  if (colCount === 0) return null;

  // Detect header row: row 0 contains mostly text (non-numeric) labels
  const row0NumericCount = nonEmpty[0]!.filter((v) => toFiniteNumber(v) !== null).length;
  const hasHeaderRow = row0NumericCount < Math.max(1, Math.ceil(colCount / 2));
  const headerRow = hasHeaderRow ? nonEmpty[0]! : null;
  const dataRows = hasHeaderRow ? nonEmpty.slice(1) : nonEmpty;
  if (dataRows.length === 0) return null;

  // Detect category column: explicit option OR col 0 is mostly non-numeric
  const col0NumericCount = dataRows.filter((r) => toFiniteNumber(r[0]) !== null).length;
  const hasCategoryColumn =
    Boolean(opts?.numericCategoryColumn) ||
    (colCount >= 2 && col0NumericCount < dataRows.length / 2);

  const firstSeriesCol = hasCategoryColumn ? 1 : 0;
  if (firstSeriesCol >= colCount) return null;

  const categories = dataRows.map((row, i) => {
    if (!hasCategoryColumn) return String(i + 1);
    const raw = row[0];
    return raw === null || raw === undefined || String(raw).trim() === ""
      ? `${i + 1}`
      : String(raw).trim();
  });

  const series: ChartSeriesData[] = [];
  for (let c = firstSeriesCol; c < colCount; c++) {
    const rawName = headerRow?.[c];
    const name =
      rawName !== null && rawName !== undefined && String(rawName).trim() !== ""
        ? String(rawName).trim()
        : `Chuỗi ${series.length + 1}`;
    const values = dataRows.map((r) => toFiniteNumber(r[c]) ?? 0);
    const hasAnyReal = dataRows.some((r) => toFiniteNumber(r[c]) !== null);
    if (hasAnyReal) series.push({ name, values });
  }

  if (series.length === 0) return null;
  return { categories, series, hasCategoryColumn };
}

const MONTH_NAMES = new Set(
  "jan feb mar apr may jun jul aug sep oct nov dec january february march april june july august september october november december".split(
    " "
  )
);

function isTimeLike(categories: readonly string[]): boolean {
  if (categories.length < 3) return false;
  let dated = 0;
  let numeric = 0;
  let lastNumber = Number.NEGATIVE_INFINITY;
  let increasing = true;
  for (const raw of categories) {
    const label = raw.trim();
    if (label === "") return false;
    const lower = label.toLowerCase().replace(/[.月]$/u, "");
    if (
      MONTH_NAMES.has(lower) ||
      /^(tháng|thg|t)\s*\d{1,2}$/i.test(label) ||
      /^[qQ][1-4](\/\d{2,4})?$/.test(label) ||
      /^quý\s*[1-4]/i.test(label)
    ) {
      dated += 1;
      continue;
    }
    if (!Number.isNaN(Date.parse(label)) && /[-/年]/u.test(label)) {
      dated += 1;
      continue;
    }
    const asNumber = Number(label);
    if (Number.isInteger(asNumber) && asNumber >= 1900 && asNumber <= 2200) {
      numeric += 1;
      if (asNumber <= lastNumber) increasing = false;
      lastNumber = asNumber;
      continue;
    }
    return false;
  }
  return dated === categories.length || (numeric === categories.length && increasing);
}

function hasNumericYearAxis(parsed: ParsedChartData): boolean {
  const firstSeries = parsed.series[0];
  return (
    !parsed.hasCategoryColumn &&
    parsed.series.length >= 2 &&
    firstSeries !== undefined &&
    isTimeLike(firstSeries.values.map((v) => String(v)))
  );
}

export function recommendCharts(
  values: readonly (readonly unknown[])[]
): ChartRecommendations | null {
  let parsed = parseChartData(values);
  if (!parsed) return null;
  if (hasNumericYearAxis(parsed)) {
    parsed = parseChartData(values, { numericCategoryColumn: true }) ?? parsed;
  }

  const rows = parsed.categories.length;
  const seriesCount = parsed.series.length;
  const firstSeries = parsed.series[0];
  if (!firstSeries || rows === 0) return null;

  const time = parsed.hasCategoryColumn && isTimeLike(parsed.categories);
  const allPositive = parsed.series.every((s) => s.values.every((v) => v >= 0));
  const longLabels =
    parsed.hasCategoryColumn &&
    parsed.categories.reduce((sum, label) => sum + label.length, 0) / rows > 12;
  const scatterCandidate = !parsed.hasCategoryColumn && seriesCount >= 2 && rows >= 5;
  const spread = (s: ChartSeriesData) =>
    s.values.reduce((max, v) => Math.max(max, Math.abs(v)), 0);
  const secondSeries = parsed.series[1];
  const mixedScales =
    seriesCount === 2 &&
    secondSeries !== undefined &&
    spread(firstSeries) > 0 &&
    spread(secondSeries) > 0 &&
    (spread(firstSeries) / spread(secondSeries) > 10 ||
      spread(secondSeries) / spread(firstSeries) > 10);

  const items: { kind: ChartKind; reason: RecommendReason }[] = [];
  const add = (kind: ChartKind, reason: RecommendReason) => {
    if (!items.some((item) => item.kind === kind)) items.push({ kind, reason });
  };

  if (scatterCandidate) add("scatter", "correlation");
  if (time) {
    add("line", "time");
    if (seriesCount > 1 && allPositive) add("area", "time");
    if (rows <= 12) add("column", "time");
  }
  if (seriesCount === 1 && rows >= 2 && rows <= 8 && allPositive) {
    add("pie", "proportion");
    add("doughnut", "proportion");
  }
  if (mixedScales) add("combo", "mixedScales");
  if (longLabels) add("bar", "longLabels");
  if (rows > 20 || seriesCount >= 4) add("line", "manyPoints");
  add("column", "comparison");
  add("bar", "comparison");
  if (!time && rows >= 3 && rows <= 8 && seriesCount >= 2 && seriesCount <= 3) {
    add("radar", "comparison");
  }
  add("line", "comparison");

  return { parsed, items: items.slice(0, 6) };
}

export function readChartDataFromSheet(
  api: SheetsApi,
  sourceRange: string
): ParsedChartData | null {
  const ctx = getCtx(api);
  if (!ctx) return null;
  const limits = { maxRows: ctx.ws.getMaxRows(), maxColumns: ctx.ws.getMaxColumns() };
  const refText = sourceRange.includes("!") ? sourceRange.split("!").pop()! : sourceRange;
  const sheetPart = sourceRange.includes("!") ? sourceRange.split("!")[0]!.replace(/^'|'$/g, "") : null;
  const ws = sheetPart
    ? (ctx.wb.getSheets().find((s) => s.getSheetName().toLowerCase() === sheetPart.toLowerCase()) ?? ctx.ws)
    : ctx.ws;
  const block = parseReference(refText, limits);
  if (!block) return null;
  const rows = Math.min(200, block.endRow - block.startRow + 1);
  const cols = Math.min(20, block.endColumn - block.startColumn + 1);
  const grid = ws.getRange(block.startRow, block.startColumn, rows, cols).getValues();
  return parseChartData(grid);
}
