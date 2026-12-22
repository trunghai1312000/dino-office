import {
  effectiveCellBorders,
  effectiveCellFill,
  generateTableModelXml,
  parseDocx,
  patchTableCellTexts,
  readSections,
  saveDocx,
  type Block,
  type CellBorder,
  type CellTextsPatch,
  type CommentInfo,
  type DocProtection,
  type DocumentProperties,
  type GeneratedBlock,
  type HeaderFooter,
  type ParaFormat,
  type ParsedDocFull,
  type Run,
  type SaveBlock,
  type SaveOptions,
  type TableCell,
  type TableModel,
  type TableParagraph,
} from "@/engines/docx-engine";
import {
  DEFAULT_PAGE_MARGINS,
  type DocxDocumentConfig,
  type PageMarginsMm,
  type PaperSize,
  type TabLeader,
  type TabStopDef,
} from "@/modules/docx/types";

const TWIPS_PER_MM = 56.6929133858;
const TWIPS_PER_PX = 15; // 1440 twips / 96 px = 15
const TWIPS_PER_PT = 20;
const TWIPS_PER_CM = 566.929133858;

export interface GenOfficeDocxImportResult {
  html: string;
  warnings: string[];
  margins: PageMarginsMm;
  configPartial: Partial<DocxDocumentConfig>;
  comments: CommentInfo[];
  properties: DocumentProperties;
  protection?: DocProtection;
  engineLabel: string;
}

export interface BridgeExportOptions {
  margins?: PageMarginsMm;
  config?: DocxDocumentConfig;
  defaultFont?: string;
  defaultFontSizePt?: number;
  comments?: CommentInfo[];
  protection?: DocProtection | null;
  headerFooterDirty?: boolean;
}

/* -------------------------------------------------------------------------- */
/* Per-tab ParsedDocFull cache (stored strictly outside React / Zustand)      */
/* -------------------------------------------------------------------------- */

const parsedDocByTab = new Map<string, ParsedDocFull>();

export function setParsedDocForTab(tabId: string, parsed: ParsedDocFull): void {
  parsedDocByTab.set(tabId, parsed);
}

export function getParsedDocForTab(tabId: string): ParsedDocFull | undefined {
  return parsedDocByTab.get(tabId);
}

export function deleteParsedDocForTab(tabId: string): void {
  parsedDocByTab.delete(tabId);
}

/* -------------------------------------------------------------------------- */
/* Unit & escaping helpers                                                    */
/* -------------------------------------------------------------------------- */

function twipsToMm(twips: number): number {
  return Math.round((twips / TWIPS_PER_MM) * 10) / 10;
}

function twipsToPx(twips: number): number {
  return Math.round((twips / TWIPS_PER_PX) * 10) / 10;
}

function twipsToPt(twips: number): number {
  return Math.round((twips / TWIPS_PER_PT) * 10) / 10;
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function preserveSpacesHtml(text: string): string {
  // Replace consecutive spaces with alternating space + &nbsp; so ProseMirror
  // keeps exact visual spacing (e.g., "ngày      tháng 06").
  const escaped = escapeHtml(text);
  return escaped.replace(/ {2,}/g, (match) => {
    let out = "";
    for (let i = 0; i < match.length; i++) {
      out += i % 2 === 0 ? "\u00A0" : " ";
    }
    return out;
  });
}

function detectPaperSize(wMm: number, hMm: number): PaperSize {
  const shortSide = Math.min(wMm, hMm);
  const longSide = Math.max(wMm, hMm);
  if (Math.abs(shortSide - 210) <= 5 && Math.abs(longSide - 297) <= 5) {
    return "A4";
  }
  if (Math.abs(shortSide - 148) <= 5 && Math.abs(longSide - 210) <= 5) {
    return "A5";
  }
  if (Math.abs(shortSide - 215.9) <= 5 && Math.abs(longSide - 279.4) <= 5) {
    return "Letter";
  }
  return "A4";
}

function normalizeHexColor(color?: string): string | null {
  if (!color) return null;
  const cleaned = color.trim().replace(/^#/, "");
  if (!cleaned || cleaned.toLowerCase() === "auto") return null;
  if (/^[0-9a-fA-F]{6}$/.test(cleaned)) return `#${cleaned}`;
  if (/^[0-9a-fA-F]{3}$/.test(cleaned)) return `#${cleaned}`;
  return null;
}

const HIGHLIGHT_MAP: Record<string, string> = {
  yellow: "#fef08a",
  green: "#bbf7d0",
  cyan: "#a5f3fc",
  magenta: "#f5d0fe",
  blue: "#bfdbfe",
  red: "#fecaca",
  darkblue: "#1e3a8a",
  darkcyan: "#155e75",
  darkgreen: "#166534",
  darkmagenta: "#86198f",
  darkred: "#991b1b",
  darkyellow: "#854d0e",
  darkgray: "#94a3b8",
  lightgray: "#e2e8f0",
  black: "#000000",
  white: "#ffffff",
};

function mapTabLeader(leader?: string): TabLeader {
  switch (leader) {
    case "dot":
      return "dot";
    case "underscore":
      return "underscore";
    case "hyphen":
      return "dash";
    default:
      return "none";
  }
}

function borderVisible(border?: CellBorder): boolean {
  if (!border) return false;
  const val = (border.style || "").toLowerCase();
  return Boolean(val && val !== "none" && val !== "nil");
}

function borderToCss(border?: CellBorder): string | null {
  if (!borderVisible(border)) return "none";
  const style = (border!.style || "single").toLowerCase();
  const widthPt =
    typeof border!.szEighths === "number" && border!.szEighths > 0
      ? Math.max(0.5, border!.szEighths / 8)
      : 0.75;
  const color = normalizeHexColor(border!.color) ?? "#0f172a";
  let cssStyle = "solid";
  if (style.includes("dash")) cssStyle = "dashed";
  else if (style.includes("dot")) cssStyle = "dotted";
  else if (style === "double") cssStyle = "double";
  return `${widthPt}pt ${cssStyle} ${color}`;
}

/* -------------------------------------------------------------------------- */
/* Run & Paragraph HTML rendering                                             */
/* -------------------------------------------------------------------------- */

function renderRunsToHtml(
  runs: Run[] | undefined,
  tabStops?: TabStopDef[]
): string {
  if (!runs || runs.length === 0) return "";
  let html = "";
  let tabIndex = 0;

  for (const run of runs) {
    // Inline picture inside run (drawing / VML horizontal rule)
    if (run.image) {
      if (run.image.dataUrl) {
        const wAttr =
          typeof run.image.widthPx === "number" && run.image.widthPx > 0
            ? ` width="${Math.round(run.image.widthPx)}"`
            : "";
        const hAttr =
          typeof run.image.heightPx === "number" && run.image.heightPx > 0
            ? ` height="${Math.round(run.image.heightPx)}"`
            : "";
        const styleParts: string[] = [];
        if (run.image.widthPx && run.image.widthPx > 0) {
          styleParts.push(`width: ${Math.round(run.image.widthPx)}px`);
        }
        if (run.image.heightPx && run.image.heightPx > 0) {
          styleParts.push(`height: ${Math.round(run.image.heightPx)}px`);
        }
        const styleAttr =
          styleParts.length > 0 ? ` style="${styleParts.join("; ")}"` : "";
        html += `<img src="${escapeHtml(run.image.dataUrl)}"${wAttr}${hAttr}${styleAttr} />`;
      }
      if (!run.text) continue;
    }

    const eff = run.effective;
    const isBold = Boolean(run.bold ?? eff?.bold);
    const isItalic = Boolean(run.italic ?? eff?.italic);
    const isUnderline = Boolean(run.underline ?? eff?.underline);
    const isStrike = Boolean(run.strike ?? eff?.strike);
    const color = normalizeHexColor(run.color ?? eff?.color);
    const bgHex =
      (run.highlight && HIGHLIGHT_MAP[run.highlight.toLowerCase()]) ||
      normalizeHexColor(run.shadingDisplay ?? run.shading);
    const fontFamily =
      run.fontAscii ?? run.font ?? eff?.fonts.ascii ?? eff?.fonts.eastAsia;
    const sizeHp = run.sizeHalfPoints ?? eff?.sizeHalfPoints;
    const sizePt = typeof sizeHp === "number" && sizeHp > 0 ? sizeHp / 2 : null;
    const vertAlign = run.vertAlign;

    const rawText = run.text ?? "";
    if (!rawText) continue;

    // Split tabs and line breaks so each becomes an explicit Tiptap node/span
    const parts = rawText.split(/(\t|\n)/);
    let inner = "";
    for (const part of parts) {
      if (part === "\t") {
        const stop = tabStops?.[tabIndex++];
        const leader = stop?.leader ?? "none";
        const posAttr = stop ? ` data-pos-cm="${stop.posCm}"` : "";
        inner += `<span data-tab-stop="true" data-leader="${leader}"${posAttr} class="vn-tab-stop vn-tab-leader-${leader}" style="min-width: 0px">\t</span>`;
      } else if (part === "\n") {
        inner += "<br />";
      } else if (part.length > 0) {
        let seg = preserveSpacesHtml(part);
        const spanStyles: string[] = [];
        if (fontFamily) spanStyles.push(`font-family: "${escapeHtml(fontFamily)}"`);
        if (sizePt !== null) spanStyles.push(`font-size: ${sizePt}pt`);
        if (color) spanStyles.push(`color: ${color}`);
        if (spanStyles.length > 0) {
          seg = `<span style="${spanStyles.join("; ")}">${seg}</span>`;
        }
        if (bgHex) {
          seg = `<mark data-color="${bgHex}" style="background-color: ${bgHex}">${seg}</mark>`;
        }
        if (vertAlign === "superscript") seg = `<sup>${seg}</sup>`;
        else if (vertAlign === "subscript") seg = `<sub>${seg}</sub>`;
        if (isStrike) seg = `<s>${seg}</s>`;
        if (isUnderline) seg = `<u>${seg}</u>`;
        if (isItalic) seg = `<em>${seg}</em>`;
        if (isBold) seg = `<strong>${seg}</strong>`;
        inner += seg;
      }
    }

    if (run.link?.href && !run.link.plain) {
      inner = `<a href="${escapeHtml(run.link.href)}" target="_blank" rel="noopener noreferrer">${inner}</a>`;
    }
    if (run.del) {
      inner = `<del data-track-del="true" data-author="${escapeHtml(run.del.author)}" data-date="${escapeHtml(run.del.date ?? "")}" class="vn-track-del">${inner}</del>`;
    } else if (run.ins) {
      inner = `<ins data-track-ins="true" data-author="${escapeHtml(run.ins.author)}" data-date="${escapeHtml(run.ins.date ?? "")}" class="vn-track-ins">${inner}</ins>`;
    }
    html += inner;
  }

  return html;
}

function buildParaAttrsAndStyles(format?: ParaFormat): {
  styles: string[];
  attrs: string[];
  tabStops: TabStopDef[];
} {
  const styles: string[] = [];
  const attrs: string[] = [];
  const tabStops: TabStopDef[] = [];

  if (!format) return { styles, attrs, tabStops };

  const eff = format.effective;
  const align = format.align ?? eff?.align;
  if (align === "center" || align === "right" || align === "left") {
    styles.push(`text-align: ${align}`);
  } else if (align === "justify" || align === "distribute") {
    styles.push("text-align: justify");
  }

  const indentLeft = format.indentLeft ?? eff?.indent.left;
  if (typeof indentLeft === "number" && indentLeft !== 0) {
    styles.push(`margin-left: ${twipsToPt(indentLeft)}pt`);
  }

  const indentRight = format.indentRight ?? eff?.indent.right;
  if (typeof indentRight === "number" && indentRight !== 0) {
    styles.push(`margin-right: ${twipsToPt(indentRight)}pt`);
  }

  const indentFirst = format.indentFirstLine ?? eff?.indent.firstLine;
  if (typeof indentFirst === "number" && indentFirst !== 0) {
    styles.push(`text-indent: ${twipsToPt(indentFirst)}pt`);
  }

  const spaceBefore = format.spaceBefore ?? eff?.spacing.before;
  if (typeof spaceBefore === "number" && spaceBefore > 0) {
    styles.push(`margin-top: ${twipsToPt(spaceBefore)}pt`);
  }

  const spaceAfter = format.spaceAfter ?? eff?.spacing.after;
  if (typeof spaceAfter === "number" && spaceAfter >= 0) {
    styles.push(`margin-bottom: ${twipsToPt(spaceAfter)}pt`);
  }

  const lineRule = format.lineRule ?? eff?.spacing.line?.rule;
  const lineRaw = format.lineRawTwips ?? eff?.spacing.line?.raw;
  const lineSpacing =
    format.lineSpacing ??
    (eff?.spacing.line?.rule === "auto" && eff.spacing.line.raw > 0
      ? eff.spacing.line.raw / 240
      : undefined);
  if ((lineRule === "exact" || lineRule === "atLeast") && lineRaw && lineRaw > 0) {
    styles.push(`line-height: ${twipsToPt(lineRaw)}pt`);
  } else if (typeof lineSpacing === "number" && lineSpacing > 0) {
    styles.push(`line-height: ${Math.round(lineSpacing * 100) / 100}`);
  }

  const bg = normalizeHexColor(format.shadingDisplay ?? format.shadingFill);
  if (bg) {
    styles.push(`background-color: ${bg}`);
  }

  if (format.borders) {
    if (format.borders.includes("b") && !format.borders.includes("t")) {
      attrs.push('data-border-preset="bottom"');
    } else if (
      format.borders.includes("t") &&
      format.borders.includes("b") &&
      format.borders.includes("l") &&
      format.borders.includes("r")
    ) {
      attrs.push('data-border-preset="box"');
    }
  }

  const rawTabs = format.tabStops;
  if (Array.isArray(rawTabs) && rawTabs.length > 0) {
    for (const ts of rawTabs) {
      if (ts.rel || ts.val === "clear") continue;
      const alignMapped: TabStopDef["align"] =
        ts.val === "center" || ts.val === "right" ? ts.val : "left";
      tabStops.push({
        posCm: Math.round((ts.pos / TWIPS_PER_CM) * 100) / 100,
        align: alignMapped,
        leader: mapTabLeader(ts.leader),
      });
    }
    if (tabStops.length > 0) {
      attrs.push(`data-tab-stops='${JSON.stringify(tabStops)}'`);
    }
  }

  return { styles, attrs, tabStops };
}

function renderParagraphBlock(
  tag: string,
  runs: Run[] | undefined,
  format: ParaFormat | undefined,
  docxIndex: number | null
): string {
  const { styles, attrs, tabStops } = buildParaAttrsAndStyles(format);
  if (docxIndex !== null) {
    attrs.push(`data-docx-index="${docxIndex}"`);
  }
  const styleAttr = styles.length > 0 ? ` style="${styles.join("; ")}"` : "";
  const extraAttrs = attrs.length > 0 ? ` ${attrs.join(" ")}` : "";
  const inner = renderRunsToHtml(runs, tabStops);
  return `<${tag}${extraAttrs}${styleAttr}>${inner}</${tag}>`;
}

/* -------------------------------------------------------------------------- */
/* Table HTML rendering (preserves tblInd < 0, colWidths, borderless mode)    */
/* -------------------------------------------------------------------------- */

function isTableBorderless(table: TableModel): boolean {
  const b = table.borders;
  const hasTableBorder =
    b &&
    (borderVisible(b.top) ||
      borderVisible(b.bottom) ||
      borderVisible(b.left) ||
      borderVisible(b.right) ||
      borderVisible(b.insideH) ||
      borderVisible(b.insideV));
  if (hasTableBorder) return false;

  // Also check cell-level borders
  for (let r = 0; r < table.rows.length; r++) {
    const row = table.rows[r];
    for (let c = 0; c < row.length; c++) {
      const cb = effectiveCellBorders(row[c]);
      if (
        cb &&
        (borderVisible(cb.top) ||
          borderVisible(cb.bottom) ||
          borderVisible(cb.left) ||
          borderVisible(cb.right))
      ) {
        return false;
      }
    }
  }
  return true;
}

function renderTableParagraph(tp: TableParagraph): string {
  return renderParagraphBlock("p", tp.runs, tp, null);
}

function renderTableCell(
  table: TableModel,
  cell: TableCell,
  rowIndex: number,
  colIndex: number,
  colWidthsPx: number[] | null
): string {
  const attrs: string[] = [];
  const styles: string[] = [];

  const span = cell.colSpan && cell.colSpan > 1 ? cell.colSpan : 1;
  if (span > 1) attrs.push(`colspan="${span}"`);

  // Compute rowspan from subsequent vMerge="continue" cells
  if (cell.vMerge === "restart") {
    let rowSpan = 1;
    for (let r = rowIndex + 1; r < table.rows.length; r++) {
      const next = table.rows[r]?.[colIndex];
      if (next?.vMerge === "continue") rowSpan++;
      else break;
    }
    if (rowSpan > 1) attrs.push(`rowspan="${rowSpan}"`);
  }

  // Exact column widths for Tiptap's colwidth attribute
  if (colWidthsPx && colWidthsPx.length > 0) {
    const widths: number[] = [];
    for (let k = 0; k < span; k++) {
      const w = colWidthsPx[colIndex + k];
      if (typeof w === "number" && w > 0) widths.push(Math.round(w));
    }
    if (widths.length === span) {
      attrs.push(`colwidth="${widths.join(",")}"`);
    }
  }

  const fill = normalizeHexColor(effectiveCellFill(cell) ?? cell.fill);
  if (fill) {
    styles.push(`background-color: ${fill}`);
    attrs.push(`data-bg="${fill}"`);
  }

  if (cell.vAlign === "center") {
    styles.push("vertical-align: middle");
    attrs.push('data-valign="middle"');
  } else if (cell.vAlign === "bottom") {
    styles.push("vertical-align: bottom");
    attrs.push('data-valign="bottom"');
  } else if (cell.vAlign === "top") {
    styles.push("vertical-align: top");
    attrs.push('data-valign="top"');
  }

  const borders = effectiveCellBorders(cell) ?? cell.borders;
  if (borders) {
    const tCss = borderToCss(borders.top);
    const bCss = borderToCss(borders.bottom);
    const lCss = borderToCss(borders.left);
    const rCss = borderToCss(borders.right);
    if (tCss) styles.push(`border-top: ${tCss}`);
    if (bCss) styles.push(`border-bottom: ${bCss}`);
    if (lCss) styles.push(`border-left: ${lCss}`);
    if (rCss) styles.push(`border-right: ${rCss}`);
  }

  const cm = cell.cellMarTwips ?? table.cellMarTwips;
  if (cm) {
    const pTop = cm.top !== undefined ? `${twipsToPx(cm.top)}px` : "0px";
    const pRight = cm.right !== undefined ? `${twipsToPx(cm.right)}px` : "7px";
    const pBottom = cm.bottom !== undefined ? `${twipsToPx(cm.bottom)}px` : "0px";
    const pLeft = cm.left !== undefined ? `${twipsToPx(cm.left)}px` : "7px";
    styles.push(`padding: ${pTop} ${pRight} ${pBottom} ${pLeft}`);
  }

  let bodyHtml = "";
  if (cell.richParas && cell.richParas.length > 0) {
    bodyHtml = cell.richParas.map(renderTableParagraph).join("");
  } else if (cell.paras && cell.paras.length > 0) {
    bodyHtml = cell.paras.map((p) => `<p>${preserveSpacesHtml(p)}</p>`).join("");
  } else {
    bodyHtml = "<p></p>";
  }

  const styleAttr = styles.length > 0 ? ` style="${styles.join("; ")}"` : "";
  const extraAttrs = attrs.length > 0 ? ` ${attrs.join(" ")}` : "";
  return `<td${extraAttrs}${styleAttr}>${bodyHtml}</td>`;
}

function extractDividerShapeHtml(block: Block): string | null {
  const xml = block.originalXml ?? "";
  const hasLineGeom =
    /<a:prstGeom[^>]*prst="line"/i.test(xml) || /<v:line\b/i.test(xml);
  const overlay = block.ruleOverlays?.[0];
  if (!hasLineGeom && !overlay) return null;

  let widthPx = overlay?.widthPx ?? 0;
  if (widthPx <= 0) {
    const emuMatch = xml.match(/<wp:extent[^>]*\bcx="(\d+)"/i);
    if (emuMatch) {
      widthPx = Math.round(Number(emuMatch[1]) / 9525);
    } else {
      const ptMatch = xml.match(/<v:line[^>]*to="([\d.]+)pt/i);
      if (ptMatch) {
        widthPx = Math.round((Number(ptMatch[1]) * 96) / 72);
      }
    }
  }
  if (!widthPx || widthPx <= 0) widthPx = 140;

  let strokeHex = normalizeHexColor(overlay?.colorHex)?.slice(1) ?? "";
  if (!strokeHex) {
    const srgbMatch = xml.match(/<a:srgbClr[^>]*val="([0-9A-Fa-f]{6})"/i);
    const vmlColorMatch = xml.match(/strokecolor="#?([0-9A-Fa-f]{6})"/i);
    strokeHex = (srgbMatch?.[1] ?? vmlColorMatch?.[1] ?? "0F172A").toUpperCase();
  }

  const shapeType = widthPx >= 400 ? "line-full" : "line-short";
  return `<div data-docx-shape="true" data-shape-type="${shapeType}" data-width="${widthPx}" data-height="12" data-fill="transparent" data-stroke="#${strokeHex}" data-stroke-width="1.5" data-align="center" data-label=""></div>`;
}

function tryRenderDividerTableAsShape(table: TableModel): string | null {
  if (table.rows.length !== 1 || table.rows[0].length !== 1) return null;
  const cell = table.rows[0][0];
  const text = (
    cell.richParas?.flatMap((p) => (p.runs ?? []).map((r) => r.text)).join("") ??
    cell.paras.join("")
  ).trim();
  if (text.length > 0) return null;

  const cb = effectiveCellBorders(cell) ?? cell.borders;
  const hasOnlyBottom =
    cb &&
    borderVisible(cb.bottom) &&
    !borderVisible(cb.top) &&
    !borderVisible(cb.left) &&
    !borderVisible(cb.right);
  const firstPara = cell.richParas?.[0];
  const isThinLine =
    typeof firstPara?.lineSpacing === "number" && firstPara.lineSpacing < 0.5;
  if (!hasOnlyBottom && !isThinLine) return null;

  const rawWidthTwips = table.colWidthsTwips?.[0] ?? 2100;
  const widthPx = Math.max(40, Math.round(rawWidthTwips / TWIPS_PER_PX));
  const stroke = normalizeHexColor(cb?.bottom?.color) ?? "#0F172A";
  const shapeType = widthPx >= 400 ? "line-full" : "line-short";
  const align = table.align ?? "center";
  return `<div data-docx-shape="true" data-shape-type="${shapeType}" data-width="${widthPx}" data-height="12" data-fill="transparent" data-stroke="${stroke}" data-stroke-width="1.5" data-align="${align}" data-label=""></div>`;
}

function renderTableBlock(table: TableModel, docxIndex: number | null): string {
  const dividerShape = tryRenderDividerTableAsShape(table);
  if (dividerShape) return dividerShape;

  const attrs: string[] = [];
  const borderless = isTableBorderless(table);
  if (borderless) attrs.push('data-layout="borderless"');
  if (docxIndex !== null) attrs.push(`data-docx-index="${docxIndex}"`);

  const colWidthsPx =
    Array.isArray(table.colWidthsTwips) && table.colWidthsTwips.length > 0
      ? table.colWidthsTwips.map((tw) => Math.max(20, Math.round(tw / TWIPS_PER_PX)))
      : null;

  const totalWidthPx = colWidthsPx
    ? colWidthsPx.reduce((acc, w) => acc + w, 0)
    : null;

  if (totalWidthPx && totalWidthPx > 0) {
    attrs.push(`data-table-width-px="${totalWidthPx}"`);
  } else if (typeof table.widthPct === "number" && table.widthPct > 0) {
    attrs.push(`data-table-width="${Math.round(table.widthPct)}"`);
  }

  // Preserve exact signed tblInd (including negative values!)
  if (typeof table.indentTwips === "number" && table.indentTwips !== 0) {
    const indentPx = Math.round(table.indentTwips / TWIPS_PER_PX);
    if (indentPx !== 0) {
      attrs.push(`data-table-indent-px="${indentPx}"`);
    }
  }

  if (table.align === "center" || table.align === "right") {
    attrs.push(`data-table-align="${table.align}"`);
  }

  if (table.cellMarTwips) {
    const padV =
      table.cellMarTwips.top !== undefined
        ? Math.round(twipsToPx(table.cellMarTwips.top))
        : null;
    const padH =
      table.cellMarTwips.left !== undefined
        ? Math.round(twipsToPx(table.cellMarTwips.left))
        : null;
    if (padV !== null) attrs.push(`data-cell-pad-v="${padV}"`);
    if (padH !== null) attrs.push(`data-cell-pad-h="${padH}"`);
  }

  let rowsHtml = "";
  for (let r = 0; r < table.rows.length; r++) {
    const row = table.rows[r];
    const rowH = table.rowHeightsTwips?.[r];
    const trStyle =
      typeof rowH === "number" && rowH > 0
        ? ` style="height: ${Math.round(twipsToPx(rowH))}px"`
        : "";
    let cellsHtml = "";
    let visualCol = 0;
    for (let c = 0; c < row.length; c++) {
      const cell = row[c];
      const span = cell.colSpan && cell.colSpan > 1 ? cell.colSpan : 1;
      if (cell.vMerge === "continue") {
        visualCol += span;
        continue;
      }
      cellsHtml += renderTableCell(table, cell, r, visualCol, colWidthsPx);
      visualCol += span;
    }
    rowsHtml += `<tr${trStyle}>${cellsHtml}</tr>`;
  }

  return `<table ${attrs.join(" ")}><tbody>${rowsHtml}</tbody></table>`;
}

/* -------------------------------------------------------------------------- */
/* Top-level block → HTML converter                                           */
/* -------------------------------------------------------------------------- */

function blockToHtml(block: Block): string {
  if (block.type === "heading") {
    const lvl = Math.min(6, Math.max(1, block.level ?? 1));
    return renderParagraphBlock(`h${lvl}`, block.runs, block.format, block.docxIndex);
  }

  if (block.type === "paragraph") {
    const parts: string[] = [];
    if (block.format?.pageBreakBefore) {
      parts.push('<div data-page-break="true"></div>');
    }
    const pHtml = renderParagraphBlock("p", block.runs, block.format, block.docxIndex);
    const divider = extractDividerShapeHtml(block);
    if (divider) {
      parts.push(`${pHtml}\n${divider}`);
    } else {
      parts.push(pHtml);
    }
    return parts.join("");
  }

  if (block.type === "listItem") {
    // Rendered inside <ul> / <ol> grouping in parsedDocToHtml
    return renderParagraphBlock("p", block.runs, block.format, block.docxIndex);
  }

  if (block.type === "table" && block.table) {
    return renderTableBlock(block.table, block.docxIndex);
  }

  if (block.type === "image" && block.imageDataUrl) {
    const w =
      typeof block.imageWidthPx === "number" && block.imageWidthPx > 0
        ? Math.round(block.imageWidthPx)
        : 0;
    const h =
      typeof block.imageHeightPx === "number" && block.imageHeightPx > 0
        ? Math.round(block.imageHeightPx)
        : 0;
    const wAttr = w > 0 ? ` width="${w}" data-width-px="${w}"` : "";
    const hAttr = h > 0 ? ` height="${h}" data-height-px="${h}"` : "";
    const align = block.imageAlign ?? block.format?.align ?? "center";
    const alignCss = align === "left" || align === "right" ? align : "center";
    const idxAttr =
      block.docxIndex !== null ? ` data-docx-index="${block.docxIndex}"` : "";
    return `<p${idxAttr} style="text-align: ${alignCss}"><img src="${escapeHtml(block.imageDataUrl)}"${wAttr}${hAttr} data-align="${alignCss}" /></p>`;
  }

  if (block.type === "passthrough") {
    const xml = block.originalXml ?? "";
    if (xml.includes('w:type="page"') || xml.includes("w:type='page'")) {
      return '<div data-page-break="true"></div>';
    }
    if (block.imageDataUrl) {
      const idxAttr =
        block.docxIndex !== null ? ` data-docx-index="${block.docxIndex}"` : "";
      return `<p${idxAttr}><img src="${escapeHtml(block.imageDataUrl)}" /></p>`;
    }
    if (block.previewText?.trim()) {
      return renderParagraphBlock(
        "p",
        [{ text: block.previewText }],
        block.format,
        block.docxIndex
      );
    }
  }

  return "";
}

function parsedDocToHtml(parsed: ParsedDocFull): string {
  const htmlParts: string[] = [];
  let i = 0;

  while (i < parsed.blocks.length) {
    const block = parsed.blocks[i];
    if (block.hidden) {
      i++;
      continue;
    }

    if (block.type === "listItem") {
      const kind = block.list?.kind === "ordered" ? "ol" : "ul";
      const items: string[] = [];
      while (i < parsed.blocks.length) {
        const cur = parsed.blocks[i];
        if (cur.hidden) {
          i++;
          continue;
        }
        if (cur.type !== "listItem") break;
        const curKind = cur.list?.kind === "ordered" ? "ol" : "ul";
        if (curKind !== kind) break;
        items.push(`<li>${blockToHtml(cur)}</li>`);
        i++;
      }
      htmlParts.push(`<${kind}>${items.join("")}</${kind}>`);
      continue;
    }

    const chunk = blockToHtml(block);
    if (chunk) htmlParts.push(chunk);
    i++;
  }

  return htmlParts.length > 0 ? htmlParts.join("") : "<p></p>";
}

/* -------------------------------------------------------------------------- */
/* Public Import API                                                          */
/* -------------------------------------------------------------------------- */

export async function importDocxWithGenOfficeEngine(
  bytes: Uint8Array,
  tabId?: string
): Promise<GenOfficeDocxImportResult> {
  const parsed = await parseDocx(bytes);
  if (tabId) {
    setParsedDocForTab(tabId, parsed);
  }

  const sections = readSections(parsed);
  const firstSettings = sections[0]?.settings;

  let margins: PageMarginsMm = { ...DEFAULT_PAGE_MARGINS };
  const configPartial: Partial<DocxDocumentConfig> = {};

  if (firstSettings) {
    const widthMm = twipsToMm(firstSettings.pageWidth);
    const heightMm = twipsToMm(firstSettings.pageHeight);
    configPartial.paperSize = detectPaperSize(widthMm, heightMm);
    configPartial.orientation =
      firstSettings.orientation === "landscape" || widthMm > heightMm
        ? "landscape"
        : "portrait";

    margins = {
      top: twipsToMm(firstSettings.marginTop),
      right: twipsToMm(firstSettings.marginRight),
      bottom: twipsToMm(firstSettings.marginBottom),
      left: twipsToMm(firstSettings.marginLeft),
    };
    configPartial.margins = margins;

    if (firstSettings.columns && firstSettings.columns > 1) {
      configPartial.columns = Math.min(3, Math.max(1, firstSettings.columns)) as
        | 1
        | 2
        | 3;
    }
  }

  if (parsed.titlePg) {
    configPartial.differentFirstPage = true;
  }
  if (parsed.evenAndOddHeaders) {
    configPartial.differentOddEven = true;
  }
  const cleanHf = (raw?: string | null) =>
    typeof raw === "string" ? raw.replace(/\uE001|\uE002/g, "").trim() : "";
  if (cleanHf(parsed.headerText)) configPartial.headerText = cleanHf(parsed.headerText);
  if (cleanHf(parsed.footerText)) configPartial.footerText = cleanHf(parsed.footerText);
  if (cleanHf(parsed.headerFirst?.text)) {
    configPartial.headerFirstText = cleanHf(parsed.headerFirst?.text);
  }
  if (cleanHf(parsed.footerFirst?.text)) {
    configPartial.footerFirstText = cleanHf(parsed.footerFirst?.text);
  }
  if (cleanHf(parsed.headerEven?.text)) {
    configPartial.headerEvenText = cleanHf(parsed.headerEven?.text);
  }
  if (cleanHf(parsed.footerEven?.text)) {
    configPartial.footerEvenText = cleanHf(parsed.footerEven?.text);
  }

  const html = parsedDocToHtml(parsed);

  return {
    html,
    warnings: [],
    margins,
    configPartial,
    comments: parsed.comments ?? [],
    properties: parsed.properties ?? {
      core: {},
      app: {},
      custom: {},
      customTypes: {},
    },
    protection: parsed.protection ?? undefined,
    engineLabel: "GenOffice docx-engine",
  };
}

/* -------------------------------------------------------------------------- */
/* Byte-preserving patch save (delegates to GenOffice saveDocx)               */
/* -------------------------------------------------------------------------- */

function stripHtmlToText(html: string): string {
  return html
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<span[^>]*data-tab-stop="true"[^>]*>[\s\S]*?<\/span>/gi, "\t")
    .replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/gi, " ")
    .replace(/&amp;/gi, "&")
    .replace(/&lt;/gi, "<")
    .replace(/&gt;/gi, ">")
    .replace(/&quot;/gi, '"')
    .replace(/&#39;|&apos;/gi, "'");
}

function normalizeTextForCompare(text: string): string {
  return text.replace(/\u00A0/g, " ").replace(/\r\n/g, "\n");
}

interface ParsedHtmlBlock {
  tag: string;
  docxIndex: number | null;
  innerHtml: string;
  fullHtml: string;
  plainText: string;
}

function extractTopLevelBlocks(html: string): ParsedHtmlBlock[] {
  const blocks: ParsedHtmlBlock[] = [];
  const blockRe =
    /<(p|h[1-6]|table|div|ul|ol)(\s[^>]*)?>([\s\S]*?)<\/\1>/gi;
  let match: RegExpExecArray | null;

  while ((match = blockRe.exec(html)) !== null) {
    const fullHtml = match[0];
    const tag = match[1].toLowerCase();
    const attrStr = match[2] ?? "";
    const innerHtml = match[3] ?? "";

    // Expand <ul>/<ol> items into individual block entries matching docx blocks
    if (tag === "ul" || tag === "ol") {
      const liRe = /<li[^>]*>([\s\S]*?)<\/li>/gi;
      let liMatch: RegExpExecArray | null;
      while ((liMatch = liRe.exec(innerHtml)) !== null) {
        const liContent = liMatch[1];
        const innerP = liContent.match(/<p(\s[^>]*)?>([\s\S]*?)<\/p>/i);
        const pAttr = innerP ? innerP[1] ?? "" : "";
        const pInner = innerP ? innerP[2] ?? "" : liContent;
        const idxMatch = pAttr.match(/data-docx-index="(\d+)"/i);
        blocks.push({
          tag: "li",
          docxIndex: idxMatch ? Number(idxMatch[1]) : null,
          innerHtml: pInner,
          fullHtml: liContent,
          plainText: normalizeTextForCompare(stripHtmlToText(pInner)),
        });
      }
      continue;
    }

    if (tag === "div" && /data-page-break="true"/i.test(attrStr)) {
      continue;
    }

    const idxMatch = attrStr.match(/data-docx-index="(\d+)"/i);
    blocks.push({
      tag,
      docxIndex: idxMatch ? Number(idxMatch[1]) : null,
      innerHtml,
      fullHtml,
      plainText: normalizeTextForCompare(stripHtmlToText(innerHtml)),
    });
  }

  return blocks;
}

function originalBlockPlainText(block: Block): string {
  if (block.type === "table" && block.table) {
    const parts: string[] = [];
    for (const row of block.table.rows) {
      for (const cell of row) {
        if (cell.vMerge === "continue") continue;
        if (cell.richParas?.length) {
          for (const tp of cell.richParas) {
            parts.push((tp.runs ?? []).map((r) => r.text ?? "").join(""));
          }
        } else if (cell.paras?.length) {
          parts.push(...cell.paras);
        }
      }
    }
    return normalizeTextForCompare(parts.join(""));
  }
  if (block.runs) {
    return normalizeTextForCompare(block.runs.map((r) => r.text ?? "").join(""));
  }
  return normalizeTextForCompare(block.previewText ?? "");
}

function parseSimpleRunsFromHtml(html: string): Run[] {
  const runs: Run[] = [];
  const tokenRe =
    /(<br\s*\/?>|<span[^>]*data-tab-stop="true"[^>]*>[\s\S]*?<\/span>|<\/?(?:strong|b|em|i|u|s|del|ins|sup|sub|span|mark|a)(?:\s[^>]*)?>|[^<]+)/gi;

  let bold = false;
  let italic = false;
  let underline = false;
  let strike = false;
  let vertAlign: Run["vertAlign"];
  let trackIns: Run["ins"] | undefined;
  let trackDel: Run["del"] | undefined;
  let match: RegExpExecArray | null;

  const extractAttr = (tag: string, attr: string): string => {
    const m = new RegExp(`${attr}="([^"]*)"`, "i").exec(tag);
    return m?.[1] ?? "";
  };

  while ((match = tokenRe.exec(html)) !== null) {
    const tok = match[0];
    if (/^<br/i.test(tok)) {
      runs.push({ text: "\n", bold: bold || undefined, italic: italic || undefined });
    } else if (/data-tab-stop="true"/i.test(tok)) {
      runs.push({ text: "\t", bold: bold || undefined, italic: italic || undefined });
    } else if (/^<(strong|b)[\s>]/i.test(tok)) bold = true;
    else if (/^<\/(strong|b)>/i.test(tok)) bold = false;
    else if (/^<(em|i)[\s>]/i.test(tok)) italic = true;
    else if (/^<\/(em|i)>/i.test(tok)) italic = false;
    else if (/^<u[\s>]/i.test(tok)) underline = true;
    else if (/^<\/u>/i.test(tok)) underline = false;
    else if (/^<ins[\s>]/i.test(tok)) {
      trackIns = {
        author: extractAttr(tok, "data-author") || "Người dùng",
        date: extractAttr(tok, "data-date") || undefined,
      };
    } else if (/^<\/ins>/i.test(tok)) {
      trackIns = undefined;
    } else if (/^<del[\s>]/i.test(tok) && /data-track-del="true"/i.test(tok)) {
      trackDel = {
        author: extractAttr(tok, "data-author") || "Người dùng",
        date: extractAttr(tok, "data-date") || undefined,
      };
    } else if (/^<\/del>/i.test(tok)) {
      trackDel = undefined;
    } else if (/^<(s|del)[\s>]/i.test(tok)) strike = true;
    else if (/^<\/s>/i.test(tok)) strike = false;
    else if (/^<sup[\s>]/i.test(tok)) vertAlign = "superscript";
    else if (/^<sub[\s>]/i.test(tok)) vertAlign = "subscript";
    else if (/^<\/(sup|sub)>/i.test(tok)) vertAlign = undefined;
    else if (!tok.startsWith("<")) {
      const text = tok
        .replace(/&nbsp;/gi, " ")
        .replace(/&amp;/gi, "&")
        .replace(/&lt;/gi, "<")
        .replace(/&gt;/gi, ">")
        .replace(/&quot;/gi, '"')
        .replace(/&#39;|&apos;/gi, "'");
      if (text.length > 0) {
        const r: Run = { text };
        if (bold) r.bold = true;
        if (italic) r.italic = true;
        if (underline) r.underline = true;
        if (strike) r.strike = true;
        if (vertAlign) r.vertAlign = vertAlign;
        if (trackIns) r.ins = trackIns;
        if (trackDel) r.del = trackDel;
        runs.push(r);
      }
    }
  }

  return runs;
}

/* -------------------------------------------------------------------------- */
/* Phase 2D — Byte-preserving Table Cell-Patch & TableModel generator         */
/* -------------------------------------------------------------------------- */

interface ParsedHtmlTableCell {
  text: string;
  paras: string[];
  runsByPara: Run[][];
  colSpan: number;
  isHeader: boolean;
  bgHex?: string;
}

export function parseHtmlTableToGrid(tableHtml: string): {
  rows: ParsedHtmlTableCell[][];
  borderless: boolean;
  indentPx?: number;
} {
  const openTagMatch = /<table(\s[^>]*)?>/i.exec(tableHtml);
  const openAttrs = openTagMatch?.[1] ?? "";
  const borderless = /data-layout="borderless"/i.test(openAttrs);
  const indMatch = /data-table-indent-px="(-?\d+(?:\.\d+)?)"/i.exec(openAttrs);
  const indentPx = indMatch ? Number(indMatch[1]) : undefined;

  const rows: ParsedHtmlTableCell[][] = [];
  const trRe = /<tr(?:\s[^>]*)?>([\s\S]*?)<\/tr>/gi;
  let trMatch: RegExpExecArray | null;
  while ((trMatch = trRe.exec(tableHtml)) !== null) {
    const trBody = trMatch[1] ?? "";
    const cells: ParsedHtmlTableCell[] = [];
    const cellRe = /<(td|th)(\s[^>]*)?>([\s\S]*?)<\/\1>/gi;
    let cellMatch: RegExpExecArray | null;
    while ((cellMatch = cellRe.exec(trBody)) !== null) {
      const tag = cellMatch[1].toLowerCase();
      const cAttrs = cellMatch[2] ?? "";
      const cBody = cellMatch[3] ?? "";
      const colSpanMatch = /colspan="(\d+)"/i.exec(cAttrs);
      const colSpan = Math.max(1, colSpanMatch ? Number(colSpanMatch[1]) : 1);
      const bgMatch = /background-color:\s*#?([0-9a-fA-F]{6})/i.exec(cAttrs);
      const bgHex = bgMatch ? bgMatch[1].toUpperCase() : undefined;

      const paraMatches = [...cBody.matchAll(/<p(?:\s[^>]*)?>([\s\S]*?)<\/p>/gi)];
      const rawParas =
        paraMatches.length > 0
          ? paraMatches.map((m) => m[1] ?? "")
          : [cBody];

      const paras = rawParas.map((pHtml) =>
        normalizeTextForCompare(stripHtmlToText(pHtml))
      );
      const runsByPara = rawParas.map((pHtml) => {
        const rs = parseSimpleRunsFromHtml(pHtml);
        return rs.length > 0 ? rs : [{ text: "" }];
      });

      cells.push({
        text: paras.join("\n"),
        paras,
        runsByPara,
        colSpan,
        isHeader: tag === "th",
        bgHex,
      });
    }
    if (cells.length > 0) rows.push(cells);
  }

  return { rows, borderless, indentPx };
}

export function buildTableModelFromHtml(tableHtml: string): TableModel {
  const { rows, borderless, indentPx } = parseHtmlTableToGrid(tableHtml);
  const colCount = rows.reduce((max, r) => {
    const span = r.reduce((s, c) => s + c.colSpan, 0);
    return Math.max(max, span);
  }, 1);

  const modelRows: TableCell[][] = rows.map((row) =>
    row.map((c) => {
      const richParas: TableParagraph[] = c.runsByPara.map((runs) => ({ runs }));
      return {
        paras: c.paras,
        richParas,
        ...(c.colSpan > 1 ? { colSpan: c.colSpan } : {}),
        ...(c.bgHex ? { fill: c.bgHex } : {}),
        ...(c.isHeader ? { bold: true } : {}),
      };
    })
  );

  const colWidthPct = Number((100 / colCount).toFixed(2));
  const colWidthsPct = Array.from({ length: colCount }, () => colWidthPct);
  const noneBorder = { style: "none" };
  const singleBorder = { style: "single", color: "CBD5E1", size: 4 };
  const b = borderless ? noneBorder : singleBorder;

  return {
    rows: modelRows,
    colWidthsPct,
    ...(typeof indentPx === "number" && indentPx !== 0
      ? { indentTwips: Math.round(indentPx * TWIPS_PER_PX) }
      : {}),
    borders: {
      top: b,
      bottom: b,
      left: b,
      right: b,
      insideH: b,
      insideV: b,
    },
  };
}

/**
 * Surgically patches modified table cells using `patchTableCellTexts` when the
 * row/column shape matches the original `TableModel` (leaving untouched cell XML
 * byte-identical). Falls back to `generateTableModelXml` when structure changed.
 */
export function patchOrRebuildTableXml(
  origTableXml: string | undefined,
  origModel: TableModel | undefined,
  tableHtml: string
): string {
  const parsed = parseHtmlTableToGrid(tableHtml);
  if (origTableXml && origModel && parsed.rows.length === origModel.rows.length) {
    let shapeMatches = true;
    const patches: Array<Array<CellTextsPatch | null>> = [];

    for (let r = 0; r < origModel.rows.length; r++) {
      const origCells = origModel.rows[r]!.filter((c) => !c.gridGap);
      const htmlCells = parsed.rows[r]!;
      if (origCells.length !== htmlCells.length) {
        shapeMatches = false;
        break;
      }
      const rowPatches: Array<CellTextsPatch | null> = [];
      for (let c = 0; c < origCells.length; c++) {
        const oc = origCells[c]!;
        const hc = htmlCells[c]!;
        const origTxt = oc.richParas?.length
          ? oc.richParas
              .map((tp) => (tp.runs ?? []).map((run) => run.text ?? "").join(""))
              .join("\n")
          : (oc.paras ?? []).join("\n");
        if (
          normalizeTextForCompare(origTxt).trim() ===
          normalizeTextForCompare(hc.text).trim()
        ) {
          rowPatches.push(null); // untouched cell — keep raw XML bytes!
        } else {
          rowPatches.push(hc.runsByPara.map((runs) => ({ runs })));
        }
      }
      patches.push(rowPatches);
    }

    if (shapeMatches) {
      return patchTableCellTexts(origTableXml, patches, origModel);
    }
  }

  return generateTableModelXml(buildTableModelFromHtml(tableHtml), origTableXml);
}

/**
 * Exports the active DOCX editor content using GenOffice's byte-preserving
 * `saveDocx` patcher whenever a `ParsedDocFull` exists for `tabId`, including
 * surgical cell-level table patching via `patchTableCellTexts` and new-table
 * XML generation via `generateTableModelXml`.
 */
export async function exportDocxWithBytePreservingPatch(
  tabId: string,
  html: string,
  options: BridgeExportOptions,
  fallbackExporter: (
    html: string,
    opts: BridgeExportOptions
  ) => Promise<Uint8Array>
): Promise<Uint8Array> {
  const parsed = getParsedDocForTab(tabId);
  if (!parsed) {
    return fallbackExporter(html, options);
  }

  try {
    const origByIndex = new Map<number, Block>();
    for (const b of parsed.blocks) {
      if (b.docxIndex !== null) origByIndex.set(b.docxIndex, b);
    }

    const htmlBlocks = extractTopLevelBlocks(html);
    if (htmlBlocks.length === 0) {
      return fallbackExporter(html, options);
    }

    const finalBlocks: SaveBlock[] = [];
    let matchedAnyOriginal = false;

    for (const hb of htmlBlocks) {
      if (hb.docxIndex !== null && origByIndex.has(hb.docxIndex)) {
        const orig = origByIndex.get(hb.docxIndex)!;
        matchedAnyOriginal = true;

        if (orig.type === "table") {
          const origTxt = originalBlockPlainText(orig).replace(/\s+/g, "");
          const curTxt = hb.plainText.replace(/\s+/g, "");
          if (origTxt === curTxt) {
            finalBlocks.push({ kind: "original", docxIndex: orig.docxIndex! });
            continue;
          }
          const elem = parsed.extras.elements[orig.docxIndex!];
          const origTableXml = elem
            ? parsed.internal.documentXml.slice(elem.start, elem.end)
            : undefined;
          const patchedXml = patchOrRebuildTableXml(
            origTableXml,
            orig.table,
            hb.fullHtml
          );
          finalBlocks.push({
            kind: "xml",
            xml: patchedXml,
            docxIndex: orig.docxIndex!,
          });
          continue;
        }

        if (orig.type === "image" || orig.type === "passthrough") {
          finalBlocks.push({ kind: "original", docxIndex: orig.docxIndex! });
          continue;
        }

        const origTxt = originalBlockPlainText(orig);
        if (origTxt === hb.plainText) {
          finalBlocks.push({ kind: "original", docxIndex: orig.docxIndex! });
          continue;
        }

        // Paragraph / heading / list item was edited — patch only this block!
        const genType: GeneratedBlock["type"] =
          orig.type === "heading"
            ? "heading"
            : orig.type === "listItem"
              ? "listItem"
              : "paragraph";
        const newRuns = parseSimpleRunsFromHtml(hb.innerHtml);
        const generated: GeneratedBlock = {
          type: genType,
          level: orig.level,
          outlineOnly: orig.outlineOnly,
          styleId: orig.styleId,
          list: orig.list,
          format: orig.format,
          rawPPr: orig.rawPPr,
          bookmarks: orig.bookmarks,
          hiddenBookmarks: orig.hiddenBookmarks,
          commentStarts: orig.commentStarts,
          commentEnds: orig.commentEnds,
          sdtShell: orig.sdtShell,
          runs: newRuns.length > 0 ? newRuns : [{ text: "" }],
        };
        finalBlocks.push({
          kind: "generated",
          docxIndex: orig.docxIndex!,
          block: generated,
        });
      } else {
        if (hb.tag === "table") {
          const tableXml = generateTableModelXml(
            buildTableModelFromHtml(hb.fullHtml)
          );
          finalBlocks.push({ kind: "xml", xml: tableXml });
          continue;
        }
        const levelMatch = hb.tag.match(/^h([1-6])$/);
        const generated: GeneratedBlock = {
          type: levelMatch ? "heading" : "paragraph",
          level: levelMatch ? Number(levelMatch[1]) : undefined,
          runs: parseSimpleRunsFromHtml(hb.innerHtml),
        };
        finalBlocks.push({ kind: "generated", block: generated });
      }
    }

    if (!matchedAnyOriginal) {
      return fallbackExporter(html, options);
    }

    const saveOpts: SaveOptions = {};
    if (options.comments !== undefined) saveOpts.comments = options.comments;
    if (options.protection !== undefined) saveOpts.protection = options.protection;
    if (options.headerFooterDirty && options.config) {
      const cfg = options.config;
      const mkHf = (text: string | undefined, withPageNum: boolean): HeaderFooter => ({
        text: text ?? "",
        ...(withPageNum ? { pageNumber: true } : {}),
      });
      saveOpts.titlePg = cfg.differentFirstPage;
      saveOpts.evenAndOddHeaders = Boolean(cfg.differentOddEven);
      saveOpts.header = mkHf(
        cfg.headerText,
        cfg.pageNumberEnabled && cfg.pageNumberPosition === "top"
      );
      saveOpts.footer = mkHf(
        cfg.footerText,
        cfg.pageNumberEnabled && cfg.pageNumberPosition === "bottom"
      );
      if (cfg.differentFirstPage) {
        saveOpts.headerFirst = mkHf(cfg.headerFirstText, false);
        saveOpts.footerFirst = mkHf(cfg.footerFirstText, false);
      }
      if (cfg.differentOddEven) {
        saveOpts.headerEven = mkHf(
          cfg.headerEvenText,
          cfg.pageNumberEnabled && cfg.pageNumberPosition === "top"
        );
        saveOpts.footerEven = mkHf(
          cfg.footerEvenText,
          cfg.pageNumberEnabled && cfg.pageNumberPosition === "bottom"
        );
      }
    }
    return await saveDocx(parsed, finalBlocks, saveOpts);
  } catch {
    return fallbackExporter(html, options);
  }
}
