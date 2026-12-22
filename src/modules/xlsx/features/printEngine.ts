/// Pure spreadsheet pagination, header/footer code expansion, scaling, and
/// print HTML builder ported from GenOffice Sheets (Apache-2.0, zero AI).

import { BooleanNumber, HorizontalAlign, type ICellData } from "@univerjs/core";
import { columnLabel } from "@/modules/xlsx/ribbon/ribbonUtils";
import { getCtx, type SheetsApi } from "@/modules/xlsx/ribbon/sheetCommands";

/* ----------------------------- Header / Footer ---------------------------- */

export interface HeaderFooterParts {
  readonly left?: string;
  readonly center?: string;
  readonly right?: string;
}

export interface HeaderFooterFields {
  readonly page: number;
  readonly total: number;
  readonly date: Date;
  readonly fileName: string;
  readonly sheetName: string;
  readonly filePath?: string;
}

const NAMED_CODES: Record<string, string> = {
  page: "P",
  pages: "N",
  date: "D",
  time: "T",
  file: "F",
  tab: "A",
  path: "Z",
};

function expandCode(code: string, fields: HeaderFooterFields, pageOffset: number): string | null {
  switch (code) {
    case "P":
      return String(fields.page + pageOffset);
    case "N":
      return String(fields.total);
    case "D":
      return fields.date.toLocaleDateString("vi-VN");
    case "T":
      return fields.date.toLocaleTimeString("vi-VN");
    case "F":
      return fields.fileName;
    case "A":
      return fields.sheetName;
    case "Z":
      return fields.filePath ?? "";
    default:
      return null;
  }
}

export function expandHeaderFooterCodes(text: string, fields: HeaderFooterFields): string {
  let out = "";
  let index = 0;
  while (index < text.length) {
    const ch = text[index] ?? "";
    if (ch !== "&") {
      out += ch;
      index += 1;
      continue;
    }
    const next = text[index + 1];
    if (next === undefined) {
      out += "&";
      break;
    }
    if (next === "&") {
      out += "&";
      index += 2;
      continue;
    }
    let code = next.toUpperCase();
    let length = 2;
    if (next === "[") {
      const close = text.indexOf("]", index + 2);
      const named =
        close === -1 ? undefined : NAMED_CODES[text.slice(index + 2, close).toLowerCase()];
      if (named === undefined) {
        out += "&[";
        index += 2;
        continue;
      }
      code = named;
      length = close + 1 - index;
    }
    let pageOffset = 0;
    if (code === "P") {
      const offset = /^([+-])(\d{1,4})/.exec(text.slice(index + length));
      if (offset) {
        pageOffset = Number(offset[2]) * (offset[1] === "-" ? -1 : 1);
        length += offset[0].length;
      }
    }
    const expanded = expandCode(code, fields, pageOffset);
    if (expanded === null) {
      out += `&${next}`;
      index += 2;
      continue;
    }
    out += expanded;
    index += length;
  }
  return out;
}

/* ------------------------------- Page Setup ------------------------------- */

export type PaperSizeId = "A4" | "A5" | "Letter" | "Legal";
export type PageOrientation = "portrait" | "landscape";
export type MarginPreset = "normal" | "narrow" | "wide";

export interface PageSetupConfig {
  paperSize: PaperSizeId;
  orientation: PageOrientation;
  margins: MarginPreset;
  scaleMode: "actual" | "fit-width" | "fit-page" | "custom";
  customScalePercent: number;
  showGridlines: boolean;
  showHeadings: boolean;
  header: HeaderFooterParts | null;
  footer: HeaderFooterParts | null;
}

export const PAPER_SIZES_PT: Record<PaperSizeId, { widthPt: number; heightPt: number; css: string }> = {
  A4: { widthPt: 595.28, heightPt: 841.89, css: "A4" },
  A5: { widthPt: 419.53, heightPt: 595.28, css: "A5" },
  Letter: { widthPt: 612, heightPt: 792, css: "Letter" },
  Legal: { widthPt: 612, heightPt: 1008, css: "Legal" },
};

export const MARGIN_PRESETS_PT: Record<
  MarginPreset,
  { top: number; bottom: number; left: number; right: number; label: string }
> = {
  normal: { top: 54, bottom: 54, left: 48, right: 48, label: "Bình thường" },
  narrow: { top: 28, bottom: 28, left: 22, right: 22, label: "Hẹp" },
  wide: { top: 72, bottom: 72, left: 72, right: 72, label: "Rộng" },
};

export const DEFAULT_PAGE_SETUP: PageSetupConfig = {
  paperSize: "A4",
  orientation: "portrait",
  margins: "normal",
  scaleMode: "fit-width",
  customScalePercent: 100,
  showGridlines: true,
  showHeadings: false,
  header: null,
  footer: { center: "Trang &P / &N" },
};

export function getPrintableDimensionsPt(setup: PageSetupConfig): {
  paperWidthPt: number;
  paperHeightPt: number;
  printableWidthPt: number;
  printableHeightPt: number;
} {
  const base = PAPER_SIZES_PT[setup.paperSize];
  const paperWidthPt = setup.orientation === "landscape" ? base.heightPt : base.widthPt;
  const paperHeightPt = setup.orientation === "landscape" ? base.widthPt : base.heightPt;
  const m = MARGIN_PRESETS_PT[setup.margins];
  return {
    paperWidthPt,
    paperHeightPt,
    printableWidthPt: Math.max(72, paperWidthPt - m.left - m.right),
    printableHeightPt: Math.max(72, paperHeightPt - m.top - m.bottom - 36), // reserve HF band
  };
}

/* ----------------------------- Pagination math ---------------------------- */

export interface PrintArea {
  readonly startRow: number;
  readonly endRow: number;
  readonly startColumn: number;
  readonly endColumn: number;
}

export interface IndexSpan {
  readonly start: number;
  readonly end: number;
}

export interface PrintPage {
  readonly area: number;
  readonly rowStart: number;
  readonly rowEnd: number;
  readonly colStart: number;
  readonly colEnd: number;
}

export interface PrintAreaHeights {
  readonly repeatedHeightPt: number;
  readonly rowHeightsPt: readonly number[];
}

export interface FitToPageInput {
  readonly printableWidthPt: number;
  readonly printableHeightPt: number;
  readonly fitToWidth: number;
  readonly fitToHeight: number;
  readonly contentWidthPt: number;
  readonly areas: readonly PrintAreaHeights[];
}

export const MIN_PRINT_SCALE = 0.1;
const SCALE_STEP = 0.005;

export function countPages(areas: readonly PrintAreaHeights[], capacityPt: number): number {
  let pages = 0;
  for (const area of areas) {
    pages += 1;
    let used = area.repeatedHeightPt;
    for (const row of area.rowHeightsPt) {
      if (used + row > capacityPt && used > area.repeatedHeightPt) {
        pages += 1;
        used = area.repeatedHeightPt;
      }
      used += row;
    }
  }
  return pages;
}

export function fitToPageScale(input: FitToPageInput): number {
  let scale = 1;
  if (input.fitToWidth > 0 && input.contentWidthPt > 0 && input.printableWidthPt > 0) {
    scale = Math.min(scale, (input.printableWidthPt * input.fitToWidth) / input.contentWidthPt);
  }
  if (input.fitToHeight > 0 && input.printableHeightPt > 0) {
    const areas = input.areas.filter(
      (a) => a.repeatedHeightPt + a.rowHeightsPt.reduce((s, h) => s + h, 0) > 0
    );
    for (const area of areas) {
      const total = area.repeatedHeightPt + area.rowHeightsPt.reduce((s, h) => s + h, 0);
      scale = Math.min(scale, (input.printableHeightPt * input.fitToHeight) / total);
    }
    scale = Math.max(scale, MIN_PRINT_SCALE);
    const overflows = (capacityPt: number) =>
      areas.some((a) => countPages([a], capacityPt) > input.fitToHeight);
    while (scale > MIN_PRINT_SCALE && overflows(input.printableHeightPt / scale)) {
      scale = Math.max(MIN_PRINT_SCALE, scale - SCALE_STEP);
    }
  }
  return Math.min(1, Math.max(MIN_PRINT_SCALE, scale));
}

export function bandIndices(
  indices: readonly number[],
  sizeOf: (index: number) => number,
  capacity: number,
  breaks: ReadonlySet<number> = new Set()
): IndexSpan[] {
  const bands: IndexSpan[] = [];
  let start: number | null = null;
  let used = 0;
  let last = -1;
  for (const index of indices) {
    const size = sizeOf(index);
    if (start !== null && (breaks.has(index) || used + size > capacity)) {
      bands.push({ start, end: last });
      start = null;
      used = 0;
    }
    if (start === null) start = index;
    used += size;
    last = index;
  }
  if (start !== null) bands.push({ start, end: last });
  return bands;
}

/* ----------------------------- Printable Grid ----------------------------- */

export interface PrintableCell {
  text: string;
  bold?: boolean;
  italic?: boolean;
  bg?: string;
  fg?: string;
  align?: "left" | "center" | "right";
  rowSpan?: number;
  colSpan?: number;
  hiddenByMerge?: boolean;
}

export interface PrintableGrid {
  rowCount: number;
  colCount: number;
  rowHeightsPt: number[];
  colWidthsPt: number[];
  cells: PrintableCell[][];
}

const PX_TO_PT = 0.75;

export function extractPrintableGrid(
  api: SheetsApi,
  maxRows = 400,
  maxCols = 40
): PrintableGrid {
  const ctx = getCtx(api);
  if (!ctx) {
    return { rowCount: 0, colCount: 0, rowHeightsPt: [], colWidthsPt: [], cells: [] };
  }
  const sheetId = ctx.ws.getSheetId();
  const snapshot = ctx.wb.save();
  const sheetData = snapshot.sheets?.[sheetId];
  const rawCellData = sheetData?.cellData ?? {};

  // Compute tight used range from non-empty cells
  let lastR = -1;
  let lastC = -1;
  for (const [rk, rowObj] of Object.entries(rawCellData)) {
    const r = Number(rk);
    if (!rowObj) continue;
    for (const [ck, rawCell] of Object.entries(rowObj)) {
      const cell = rawCell as ICellData | null | undefined;
      if (!cell) continue;
      const hasContent =
        (cell.v !== undefined && cell.v !== null && cell.v !== "") ||
        (typeof cell.f === "string" && cell.f !== "") ||
        Boolean(cell.p);
      if (hasContent) {
        const c = Number(ck);
        if (r > lastR) lastR = r;
        if (c > lastC) lastC = c;
      }
    }
  }

  if (lastR < 0 || lastC < 0) {
    return { rowCount: 0, colCount: 0, rowHeightsPt: [], colWidthsPt: [], cells: [] };
  }

  const rowCount = Math.min(maxRows, lastR + 1);
  const colCount = Math.min(maxCols, lastC + 1);
  const rowHeightsPt: number[] = [];
  const colWidthsPt: number[] = [];

  for (let r = 0; r < rowCount; r++) {
    rowHeightsPt.push(Math.max(14, (ctx.ws.getRowHeight(r) || 22) * PX_TO_PT));
  }
  for (let c = 0; c < colCount; c++) {
    colWidthsPt.push(Math.max(24, (ctx.ws.getColumnWidth(c) || 88) * PX_TO_PT));
  }

  const rangeValues = ctx.ws.getRange(0, 0, rowCount, colCount).getValues();
  const stylesDict = snapshot.styles ?? {};

  const cells: PrintableCell[][] = Array.from({ length: rowCount }, (_, r) =>
    Array.from({ length: colCount }, (_, c) => {
      const val = rangeValues[r]?.[c];
      const cellMeta = rawCellData[r]?.[c];
      const s =
        typeof cellMeta?.s === "string"
          ? stylesDict[cellMeta.s]
          : (cellMeta?.s ?? undefined);
      const align =
        s?.ht === HorizontalAlign.CENTER
          ? "center"
          : s?.ht === HorizontalAlign.RIGHT
            ? "right"
            : s?.ht === HorizontalAlign.LEFT
              ? "left"
              : typeof val === "number"
                ? "right"
                : "left";
      return {
        text: val === null || val === undefined ? "" : String(val),
        bold: s?.bl === BooleanNumber.TRUE,
        italic: s?.it === BooleanNumber.TRUE,
        bg: s?.bg?.rgb ?? undefined,
        fg: s?.cl?.rgb ?? undefined,
        align,
      };
    })
  );

  for (const m of sheetData?.mergeData ?? []) {
    if (m.startRow >= rowCount || m.startColumn >= colCount) continue;
    const endR = Math.min(rowCount - 1, m.endRow);
    const endC = Math.min(colCount - 1, m.endColumn);
    const anchor = cells[m.startRow]?.[m.startColumn];
    if (anchor) {
      anchor.rowSpan = endR - m.startRow + 1;
      anchor.colSpan = endC - m.startColumn + 1;
    }
    for (let r = m.startRow; r <= endR; r++) {
      for (let c = m.startColumn; c <= endC; c++) {
        if (r === m.startRow && c === m.startColumn) continue;
        const hidden = cells[r]?.[c];
        if (hidden) hidden.hiddenByMerge = true;
      }
    }
  }

  return { rowCount, colCount, rowHeightsPt, colWidthsPt, cells };
}

export function paginateSheet(
  grid: PrintableGrid,
  setup: PageSetupConfig
): { pages: PrintPage[]; scale: number } {
  if (grid.rowCount === 0 || grid.colCount === 0) {
    return { pages: [], scale: 1 };
  }
  const dims = getPrintableDimensionsPt(setup);
  const headingW = setup.showHeadings ? 26 : 0;
  const headingH = setup.showHeadings ? 18 : 0;
  const contentWidthPt = grid.colWidthsPt.reduce((s, w) => s + w, 0) + headingW;

  let scale = 1;
  if (setup.scaleMode === "custom") {
    scale = Math.max(MIN_PRINT_SCALE, Math.min(2, setup.customScalePercent / 100));
  } else if (setup.scaleMode === "fit-width") {
    scale = fitToPageScale({
      printableWidthPt: dims.printableWidthPt,
      printableHeightPt: dims.printableHeightPt,
      fitToWidth: 1,
      fitToHeight: 0,
      contentWidthPt,
      areas: [{ repeatedHeightPt: headingH, rowHeightsPt: grid.rowHeightsPt }],
    });
  } else if (setup.scaleMode === "fit-page") {
    scale = fitToPageScale({
      printableWidthPt: dims.printableWidthPt,
      printableHeightPt: dims.printableHeightPt,
      fitToWidth: 1,
      fitToHeight: 1,
      contentWidthPt,
      areas: [{ repeatedHeightPt: headingH, rowHeightsPt: grid.rowHeightsPt }],
    });
  }

  const pageWidthPt = dims.printableWidthPt / scale - headingW;
  const pageHeightPt = dims.printableHeightPt / scale - headingH;
  const rowBands = bandIndices(
    Array.from({ length: grid.rowCount }, (_, i) => i),
    (i) => grid.rowHeightsPt[i] ?? 18,
    Math.max(36, pageHeightPt)
  );
  const colBands = bandIndices(
    Array.from({ length: grid.colCount }, (_, i) => i),
    (i) => grid.colWidthsPt[i] ?? 64,
    Math.max(48, pageWidthPt)
  );

  const pages: PrintPage[] = [];
  for (const cb of colBands) {
    for (const rb of rowBands) {
      pages.push({
        area: 0,
        rowStart: rb.start,
        rowEnd: rb.end,
        colStart: cb.start,
        colEnd: cb.end,
      });
    }
  }
  return { pages, scale };
}

function escapeHtml(text: string): string {
  return text
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
}

export function buildPrintHtml(
  grid: PrintableGrid,
  setup: PageSetupConfig,
  meta: { fileName: string; sheetName: string }
): string {
  const { pages, scale } = paginateSheet(grid, setup);
  const paper = PAPER_SIZES_PT[setup.paperSize];
  const m = MARGIN_PRESETS_PT[setup.margins];
  const now = new Date();
  const total = Math.max(1, pages.length);

  const renderHfRow = (parts: HeaderFooterParts | null, page: number, cls: string) => {
    if (!parts || (!parts.left && !parts.center && !parts.right)) return "";
    const fields: HeaderFooterFields = {
      page,
      total,
      date: now,
      fileName: meta.fileName,
      sheetName: meta.sheetName,
    };
    return `<div class="${cls}">
      <span>${escapeHtml(expandHeaderFooterCodes(parts.left ?? "", fields))}</span>
      <span>${escapeHtml(expandHeaderFooterCodes(parts.center ?? "", fields))}</span>
      <span>${escapeHtml(expandHeaderFooterCodes(parts.right ?? "", fields))}</span>
    </div>`;
  };

  const pageBlocks = pages.map((pg, idx) => {
    const colIndices = Array.from({ length: pg.colEnd - pg.colStart + 1 }, (_, i) => pg.colStart + i);
    const colgroup =
      (setup.showHeadings ? `<col style="width:26pt" />` : "") +
      colIndices.map((c) => `<col style="width:${(grid.colWidthsPt[c] ?? 64).toFixed(1)}pt" />`).join("");

    const thead = setup.showHeadings
      ? `<thead><tr><th class="hdr"></th>${colIndices
          .map((c) => `<th class="hdr">${columnLabel(c)}</th>`)
          .join("")}</tr></thead>`
      : "";

    const rowsHtml: string[] = [];
    for (let r = pg.rowStart; r <= pg.rowEnd; r++) {
      const h = (grid.rowHeightsPt[r] ?? 18).toFixed(1);
      const cellsHtml = colIndices
        .map((c) => {
          const cell = grid.cells[r]?.[c];
          if (!cell || cell.hiddenByMerge) return "";
          const styles: string[] = [];
          if (cell.bold) styles.push("font-weight:700");
          if (cell.italic) styles.push("font-style:italic");
          if (cell.bg) styles.push(`background:${cell.bg}`);
          if (cell.fg) styles.push(`color:${cell.fg}`);
          if (cell.align) styles.push(`text-align:${cell.align}`);
          const rs = cell.rowSpan && cell.rowSpan > 1 ? ` rowspan="${cell.rowSpan}"` : "";
          const cs = cell.colSpan && cell.colSpan > 1 ? ` colspan="${cell.colSpan}"` : "";
          return `<td${rs}${cs} style="${styles.join(";")}">${escapeHtml(cell.text)}</td>`;
        })
        .join("");
      rowsHtml.push(
        `<tr style="height:${h}pt">${setup.showHeadings ? `<th class="hdr">${r + 1}</th>` : ""}${cellsHtml}</tr>`
      );
    }

    return `<section class="print-page">
      ${renderHfRow(setup.header, idx + 1, "hf-bar hf-top")}
      <div class="sheet-wrap" style="transform:scale(${scale.toFixed(3)});transform-origin:top left;">
        <table class="${setup.showGridlines ? "with-grid" : ""}">
          <colgroup>${colgroup}</colgroup>
          ${thead}
          <tbody>${rowsHtml.join("")}</tbody>
        </table>
      </div>
      ${renderHfRow(setup.footer, idx + 1, "hf-bar hf-bot")}
    </section>`;
  });

  const bodyContent =
    pageBlocks.length > 0
      ? pageBlocks.join("")
      : `<section class="print-page"><p style="color:#64748b;font-size:10pt;">Trang tính trống — không có dữ liệu để in.</p></section>`;

  return `<!doctype html>
<html lang="vi">
<head>
<meta charset="utf-8" />
<title>${escapeHtml(meta.fileName)} - ${escapeHtml(meta.sheetName)}</title>
<style>
  @page {
    size: ${paper.css} ${setup.orientation};
    margin: ${m.top}pt ${m.right}pt ${m.bottom}pt ${m.left}pt;
  }
  * { box-sizing: border-box; }
  body {
    margin: 0;
    padding: 0;
    font-family: "Be Vietnam Pro", Arial, sans-serif;
    color: #0f172a;
    background: #fff;
  }
  .print-page {
    page-break-after: always;
    break-after: page;
    display: flex;
    flex-direction: column;
    min-height: 100%;
  }
  .print-page:last-child {
    page-break-after: auto;
    break-after: auto;
  }
  .hf-bar {
    display: flex;
    justify-content: space-between;
    font-size: 8.5pt;
    color: #475569;
    padding: 2pt 0;
  }
  .hf-top { margin-bottom: 6pt; border-bottom: 0.5pt solid #e2e8f0; }
  .hf-bot { margin-top: 8pt; border-top: 0.5pt solid #e2e8f0; }
  .sheet-wrap { overflow: visible; }
  table {
    border-collapse: collapse;
    table-layout: fixed;
    font-size: 9.5pt;
  }
  td, th.hdr {
    padding: 2pt 4pt;
    overflow: hidden;
    text-overflow: ellipsis;
    white-space: nowrap;
  }
  table.with-grid td {
    border: 0.5pt solid #cbd5e1;
  }
  th.hdr {
    background: #f1f5f9;
    color: #475569;
    font-weight: 600;
    font-size: 8pt;
    text-align: center;
    border: 0.5pt solid #cbd5e1;
  }
</style>
</head>
<body>${bodyContent}</body>
</html>`;
}
