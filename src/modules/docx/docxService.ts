import {
  AlignmentType,
  BorderStyle,
  Document,
  ExternalHyperlink,
  Footer,
  Header,
  HeadingLevel,
  ImageRun,
  LeaderType,
  LineRuleType,
  Packer,
  PageNumber,
  PageOrientation,
  Paragraph,
  TabStopType,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  VerticalAlign,
  WidthType,
  convertMillimetersToTwip,
  type ITableCellBorders,
} from "docx";
import mammoth from "mammoth";
import { getTabBuffer } from "@/services/documentBufferStore";
import { readBytesFromDisk } from "@/services/fileService";
import type { DocumentTab } from "@/types";
import type { CommentInfo, DocProtection, DocumentProperties } from "@/engines/docx-engine";
import { importDocxWithGenOfficeEngine } from "@/modules/docx/docxEngineBridge";
import { importOoxmlDocxBytes } from "@/modules/docx/ooxmlImporter";
import {
  DEFAULT_DOCX_CONFIG,
  DEFAULT_PAGE_MARGINS,
  getPaperDimensionsMm,
  type DocxDocumentConfig,
  type PageMarginsMm,
  type TabStopDef,
} from "@/modules/docx/types";

export interface DocxImportResult {
  html: string;
  warnings: string[];
  margins?: PageMarginsMm;
  configPartial?: Partial<DocxDocumentConfig>;
  comments?: CommentInfo[];
  properties?: DocumentProperties;
  protection?: DocProtection;
  engineLabel?: string;
}

export interface DocxExportOptions {
  margins?: PageMarginsMm;
  config?: DocxDocumentConfig;
  defaultFont?: string;
  defaultFontSizePt?: number;
}

// PDF conversion supplies the DOCX directly, including when Save As is cancelled
// or a browser download has no readable filesystem path.
export async function loadDocxTabBytes(tab: DocumentTab): Promise<Uint8Array | null> {
  const buffer = getTabBuffer(tab.id);
  if (buffer) return buffer;
  return tab.isExistingDiskFile && tab.filePath ? readBytesFromDisk(tab.filePath) : null;
}

export async function importDocxBytesToHtml(
  bytes: Uint8Array,
  tabId?: string
): Promise<DocxImportResult> {
  try {
    const go = await importDocxWithGenOfficeEngine(bytes, tabId);
    return {
      html: go.html,
      warnings: go.warnings,
      margins: go.margins,
      configPartial: go.configPartial,
      comments: go.comments,
      properties: go.properties,
      protection: go.protection,
      engineLabel: go.engineLabel,
    };
  } catch {
    // Fallback to legacy built-in OOXML importer
  }

  try {
    const ooxml = await importOoxmlDocxBytes(bytes);
    return {
      html: ooxml.html,
      warnings: [],
      margins: ooxml.margins,
      configPartial: ooxml.configPartial,
      engineLabel: "OOXML Importer",
    };
  } catch {
    // Fallback to mammoth for legacy/unusual DOCX structures
  }

  try {
    const cleanBuffer = bytes.slice().buffer;
    const isBrowser = typeof window !== "undefined";
    const input =
      !isBrowser && typeof Buffer !== "undefined"
        ? { buffer: Buffer.from(bytes) }
        : { arrayBuffer: cleanBuffer };
    const result = await mammoth.convertToHtml(input, {
      convertImage: mammoth.images.imgElement((image) =>
        image.read("base64").then((base64) => ({
          src: `data:${image.contentType};base64,${base64}`,
        }))
      ),
    });
    const warnings = result.messages
      .filter((m) => m.type === "warning" && m.message)
      .map((m) => m.message);

    return {
      html: result.value?.trim() ? result.value : "<p></p>",
      warnings,
    };
  } catch {
    throw new Error(
      "Không thể đọc tệp .docx. Tệp có thể bị hỏng hoặc không đúng định dạng OOXML."
    );
  }
}

/* -------------------------------------------------------------------------- */
/* Zero-dependency HTML fragment parser (works identically in WebView2 & Node) */
/* -------------------------------------------------------------------------- */

interface HtmlNode {
  type: "element" | "text";
  tag?: string;
  attrs?: Record<string, string>;
  children?: HtmlNode[];
  text?: string;
}

const VOID_TAGS = new Set(["br", "hr", "img", "meta", "link", "input", "col"]);

function decodeHtmlEntities(input: string): string {
  return input
    .replace(/&nbsp;/gi, " ")
    .replace(/&amp;/gi, "&")
    .replace(/&lt;/gi, "<")
    .replace(/&gt;/gi, ">")
    .replace(/&quot;/gi, '"')
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/&#(\d+);/g, (_, code) => String.fromCharCode(Number(code)))
    .replace(/&#x([0-9a-f]+);/gi, (_, hex) =>
      String.fromCharCode(parseInt(hex, 16))
    );
}

function parseAttributes(rawAttrs: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  const attrRegex =
    /([a-zA-Z_:][-a-zA-Z0-9_:.]*)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'=<>`]+)))?/g;
  let match: RegExpExecArray | null;
  while ((match = attrRegex.exec(rawAttrs)) !== null) {
    const key = match[1].toLowerCase();
    const val = match[2] ?? match[3] ?? match[4] ?? "";
    attrs[key] = decodeHtmlEntities(val);
  }
  return attrs;
}

function parseHtmlFragment(html: string): HtmlNode[] {
  const root: HtmlNode = { type: "element", tag: "root", children: [] };
  const stack: HtmlNode[] = [root];
  const tokenRegex = /<!--[\s\S]*?-->|<\/?[^>]+>|[^<]+/g;
  let match: RegExpExecArray | null;

  while ((match = tokenRegex.exec(html)) !== null) {
    const token = match[0];
    if (token.startsWith("<!--")) continue;

    if (token.startsWith("</")) {
      const closeTag = token.slice(2, -1).trim().toLowerCase();
      for (let i = stack.length - 1; i >= 1; i--) {
        if (stack[i].tag === closeTag) {
          stack.length = i;
          break;
        }
      }
      continue;
    }

    if (token.startsWith("<")) {
      const selfClosing = token.endsWith("/>");
      const inner = token.slice(1, selfClosing ? -2 : -1).trim();
      const firstSpace = inner.search(/\s/);
      const tag = (firstSpace === -1 ? inner : inner.slice(0, firstSpace)).toLowerCase();
      if (!tag) continue;

      const rawAttrs = firstSpace === -1 ? "" : inner.slice(firstSpace + 1);
      const node: HtmlNode = {
        type: "element",
        tag,
        attrs: parseAttributes(rawAttrs),
        children: [],
      };
      stack[stack.length - 1].children!.push(node);

      if (!selfClosing && !VOID_TAGS.has(tag)) {
        stack.push(node);
      }
      continue;
    }

    const decoded = decodeHtmlEntities(token);
    if (decoded) {
      stack[stack.length - 1].children!.push({
        type: "text",
        text: decoded,
      });
    }
  }

  return root.children ?? [];
}

function parseInlineStyle(styleStr?: string): Record<string, string> {
  const map: Record<string, string> = {};
  if (!styleStr) return map;
  for (const part of styleStr.split(";")) {
    const colon = part.indexOf(":");
    if (colon === -1) continue;
    const key = part.slice(0, colon).trim().toLowerCase();
    const val = part.slice(colon + 1).trim();
    if (key && val) map[key] = val;
  }
  return map;
}

function parseAlignment(
  style: Record<string, string>
): (typeof AlignmentType)[keyof typeof AlignmentType] | undefined {
  const align = style["text-align"]?.toLowerCase();
  switch (align) {
    case "center":
      return AlignmentType.CENTER;
    case "right":
    case "end":
      return AlignmentType.RIGHT;
    case "justify":
      return AlignmentType.JUSTIFIED;
    case "left":
    case "start":
      return AlignmentType.LEFT;
    default:
      return undefined;
  }
}

function parseLengthTwip(val?: string): number | undefined {
  if (!val) return undefined;
  const m = val.trim().match(/^(-?[\d.]+)\s*(pt|px|cm|mm)?$/i);
  if (!m) return undefined;
  const num = Number(m[1]);
  if (!Number.isFinite(num)) return undefined;
  const unit = (m[2] ?? "pt").toLowerCase();
  if (unit === "px") return Math.round(num * 15);
  if (unit === "cm") return convertMillimetersToTwip(num * 10);
  if (unit === "mm") return convertMillimetersToTwip(num);
  return Math.round(num * 20);
}

function normalizeColorHex(color?: string): string | undefined {
  if (!color) return undefined;
  const trimmed = color.trim();
  if (/^#[0-9a-fA-F]{6}$/.test(trimmed)) return trimmed.slice(1).toUpperCase();
  if (/^#[0-9a-fA-F]{3}$/.test(trimmed)) {
    return `${trimmed[1]}${trimmed[1]}${trimmed[2]}${trimmed[2]}${trimmed[3]}${trimmed[3]}`.toUpperCase();
  }
  const rgbMatch = trimmed.match(/rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)/i);
  if (rgbMatch) {
    const toHex = (n: string) =>
      Math.max(0, Math.min(255, Number(n))).toString(16).padStart(2, "0");
    return `${toHex(rgbMatch[1])}${toHex(rgbMatch[2])}${toHex(rgbMatch[3])}`.toUpperCase();
  }
  return undefined;
}

function parseFontSizeHalfPt(value?: string): number | undefined {
  if (!value) return undefined;
  const match = value.trim().match(/^([\d.]+)\s*(pt|px)?$/i);
  if (!match) return undefined;
  const num = Number(match[1]);
  if (!Number.isFinite(num) || num <= 0) return undefined;
  const unit = (match[2] ?? "pt").toLowerCase();
  const pt = unit === "px" ? num * 0.75 : num;
  return Math.round(pt * 2);
}

function cleanFontFamily(raw?: string): string | undefined {
  if (!raw) return undefined;
  const first = raw.split(",")[0]?.trim().replace(/^["']|["']$/g, "");
  return first || undefined;
}

function base64ToUint8Array(base64: string): Uint8Array {
  const clean = base64.replace(/\s+/g, "");
  if (typeof globalThis.atob === "function") {
    const binary = globalThis.atob(clean);
    const out = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) {
      out[i] = binary.charCodeAt(i);
    }
    return out;
  }
  return Uint8Array.from(Buffer.from(clean, "base64"));
}

interface InlineRunStyle {
  bold?: boolean;
  italics?: boolean;
  underline?: boolean;
  strike?: boolean;
  superScript?: boolean;
  subScript?: boolean;
  color?: string;
  highlightHex?: string;
  font?: string;
  sizeHalfPt?: number;
}

type ParagraphChild = TextRun | ImageRun | ExternalHyperlink;

function readPngOrJpegSize(
  bytes: Uint8Array
): { width: number; height: number } | null {
  // PNG: signature 89 50 4E 47, IHDR width at offset 16, height at offset 20 (big-endian u32)
  if (
    bytes.length >= 24 &&
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47
  ) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const width = view.getUint32(16, false);
    const height = view.getUint32(20, false);
    if (width > 0 && height > 0) return { width, height };
  }

  // JPEG: FF D8 ... SOF0 (C0) / SOF1 (C1) / SOF2 (C2) marker
  if (bytes.length >= 4 && bytes[0] === 0xff && bytes[1] === 0xd8) {
    let offset = 2;
    while (offset + 9 < bytes.length) {
      if (bytes[offset] !== 0xff) break;
      const marker = bytes[offset + 1];
      offset += 2;
      if (marker === 0xd9 || marker === 0xda) break;
      if (marker >= 0xd0 && marker <= 0xd7) continue;
      if (offset + 2 > bytes.length) break;
      const segLen = (bytes[offset] << 8) | bytes[offset + 1];
      if (segLen < 2 || offset + segLen > bytes.length) break;
      if (marker === 0xc0 || marker === 0xc1 || marker === 0xc2) {
        const height = (bytes[offset + 3] << 8) | bytes[offset + 4];
        const width = (bytes[offset + 5] << 8) | bytes[offset + 6];
        if (width > 0 && height > 0) return { width, height };
        break;
      }
      offset += segLen;
    }
  }

  return null;
}

function buildImageRunFromSrc(
  src: string,
  widthPx?: number,
  heightPx?: number
): ImageRun | null {
  const match = src.match(/^data:(image\/(?:png|jpeg|jpg));base64,(.+)$/i);
  if (!match) return null;
  const data = base64ToUint8Array(match[2]);
  const natural = readPngOrJpegSize(data);

  let w: number;
  let h: number;
  if (widthPx && widthPx > 10 && heightPx && heightPx > 10) {
    w = Math.min(680, Math.round(widthPx));
    h = Math.round((w / widthPx) * heightPx);
  } else if (widthPx && widthPx > 10) {
    w = Math.min(680, Math.round(widthPx));
    h = natural ? Math.max(10, Math.round((w / natural.width) * natural.height)) : Math.round(w * 0.65);
  } else if (heightPx && heightPx > 10) {
    h = Math.min(820, Math.round(heightPx));
    w = natural ? Math.max(10, Math.round((h / natural.height) * natural.width)) : Math.round(h / 0.65);
  } else if (natural) {
    w = Math.min(600, natural.width);
    h = Math.max(10, Math.round((w / natural.width) * natural.height));
  } else {
    w = 240;
    h = Math.round(w * 0.65);
  }

  return new ImageRun({
    data,
    transformation: { width: w, height: h },
  });
}

function normalizeExportText(raw: string): string {
  // Convert &nbsp; (\u00A0) back to normal ASCII space so Word handles wrapping naturally
  return raw.replace(/\u00A0/g, " ").replace(/\r?\n/g, " ");
}

function collectInlineChildren(
  nodes: HtmlNode[],
  inherited: InlineRunStyle
): ParagraphChild[] {
  const runs: ParagraphChild[] = [];

  for (const node of nodes) {
    if (node.type === "text") {
      const text = node.text ?? "";
      if (!text || /^[\r\n]+$/.test(text)) continue;
      runs.push(
        new TextRun({
          text: normalizeExportText(text),
          bold: inherited.bold,
          italics: inherited.italics,
          underline: inherited.underline ? {} : undefined,
          strike: inherited.strike,
          superScript: inherited.superScript,
          subScript: inherited.subScript,
          color: inherited.color,
          shading: inherited.highlightHex
            ? { fill: inherited.highlightHex }
            : undefined,
          font: inherited.font,
          size: inherited.sizeHalfPt,
        })
      );
      continue;
    }

    const tag = node.tag ?? "";
    if (tag === "br") {
      runs.push(new TextRun({ break: 1 }));
      continue;
    }

    if (tag === "span" && node.attrs?.["data-tab-stop"] === "true") {
      runs.push(new TextRun({ text: "\t", font: inherited.font, size: inherited.sizeHalfPt }));
      continue;
    }

    if (tag === "span" && node.attrs?.["data-docx-equation"] === "true") {
      const latex = node.attrs?.["data-latex"] || "";
      runs.push(
        new TextRun({
          text: normalizeExportText(latex),
          italics: true,
          font: "Cambria Math",
          size: inherited.sizeHalfPt,
        })
      );
      continue;
    }

    if (tag === "sup" && node.attrs?.["data-docx-note-ref"]) {
      const marker = (node.children ?? []).map((c) => c.text ?? "").join("");
      runs.push(
        new TextRun({
          text: normalizeExportText(marker),
          superScript: true,
          font: inherited.font,
          size: inherited.sizeHalfPt,
        })
      );
      continue;
    }

    if (tag === "a" && node.attrs?.href) {
      const linkRuns = collectInlineChildren(node.children ?? [], {
        ...inherited,
        color: "2563EB",
        underline: true,
      }).filter((c): c is TextRun => c instanceof TextRun);
      runs.push(
        new ExternalHyperlink({
          link: node.attrs.href,
          children: linkRuns,
        })
      );
      continue;
    }

    if (tag === "img") {
      const imgStyle = parseInlineStyle(node.attrs?.style);
      const widthPx =
        Number(node.attrs?.["data-width-px"]) ||
        (imgStyle["width"]?.endsWith("px") ? parseFloat(imgStyle["width"]) : undefined);
      const heightPx =
        Number(node.attrs?.["data-height-px"]) ||
        (imgStyle["height"]?.endsWith("px") ? parseFloat(imgStyle["height"]) : undefined);
      const imgRun = buildImageRunFromSrc(node.attrs?.src ?? "", widthPx, heightPx);
      if (imgRun) runs.push(imgRun);
      continue;
    }

    const style = parseInlineStyle(node.attrs?.style);
    const nextStyle: InlineRunStyle = { ...inherited };

    if (tag === "strong" || tag === "b") nextStyle.bold = true;
    if (tag === "em" || tag === "i") nextStyle.italics = true;
    if (tag === "u") nextStyle.underline = true;
    if (tag === "s" || tag === "del" || tag === "strike") nextStyle.strike = true;
    if (tag === "sup") {
      nextStyle.superScript = true;
      nextStyle.subScript = false;
    }
    if (tag === "sub") {
      nextStyle.subScript = true;
      nextStyle.superScript = false;
    }
    if (tag === "mark") {
      nextStyle.highlightHex =
        normalizeColorHex(style["background-color"]) ?? "FEF08A";
    }

    const fontWeight = style["font-weight"]?.toLowerCase();
    if (fontWeight === "bold" || Number(fontWeight) >= 600) nextStyle.bold = true;
    if (style["font-style"]?.toLowerCase() === "italic") nextStyle.italics = true;
    if (style["text-decoration"]?.toLowerCase().includes("underline")) {
      nextStyle.underline = true;
    }

    const color = normalizeColorHex(style["color"]);
    if (color) nextStyle.color = color;

    const bgColor = normalizeColorHex(style["background-color"]);
    if (bgColor && tag !== "mark") nextStyle.highlightHex = bgColor;

    const font = cleanFontFamily(style["font-family"]);
    if (font) nextStyle.font = font;

    const sizeHalfPt = parseFontSizeHalfPt(style["font-size"]);
    if (sizeHalfPt) nextStyle.sizeHalfPt = sizeHalfPt;

    runs.push(...collectInlineChildren(node.children ?? [], nextStyle));
  }

  return runs;
}

const NO_BORDER = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const THIN_BORDER = { style: BorderStyle.SINGLE, size: 4, color: "94A3B8" };

function parseCssBorderSpec(spec?: string) {
  if (!spec) return undefined;
  const trimmed = spec.trim().toLowerCase();
  if (trimmed === "none" || trimmed === "0") return NO_BORDER;
  const pxMatch = spec.match(/([\d.]+)px/i);
  const colorMatch = spec.match(/(#[0-9a-fA-F]{3,6}|rgb\([^)]+\))/i);
  const widthPx = pxMatch ? Number(pxMatch[1]) : 1;
  const colorHex = normalizeColorHex(colorMatch?.[1]) ?? "64748B";
  return {
    style: BorderStyle.SINGLE,
    size: Math.max(4, Math.round(widthPx * 6)),
    color: colorHex,
  };
}

function mapVerticalAlign(val?: string) {
  if (val === "middle") return VerticalAlign.CENTER;
  if (val === "bottom") return VerticalAlign.BOTTOM;
  return VerticalAlign.TOP;
}

function convertTableNode(
  tableNode: HtmlNode,
  defaultStyle: InlineRunStyle,
  printableWidthTwips: number
): Table | null {
  const layout = tableNode.attrs?.["data-layout"] ?? "";
  const isBorderless =
    layout === "nd30-header" ||
    layout === "nd30-footer" ||
    layout === "borderless";
  const tableStyle = parseInlineStyle(tableNode.attrs?.style);
  const tableWidthPxAttr = Number(tableNode.attrs?.["data-table-width-px"]);
  const tableWidthPx =
    Number.isFinite(tableWidthPxAttr) && tableWidthPxAttr > 0
      ? tableWidthPxAttr
      : tableStyle["width"]?.endsWith("px")
        ? parseFloat(tableStyle["width"])
        : 0;
  const tableWidthPct = Number(tableNode.attrs?.["data-table-width"]) || 100;

  const tableIndentPxAttr = Number(tableNode.attrs?.["data-table-indent-px"]);
  const tableIndentPx = Number.isFinite(tableIndentPxAttr) && tableIndentPxAttr !== 0
    ? tableIndentPxAttr
    : tableStyle["margin-left"]?.endsWith("px")
      ? parseFloat(tableStyle["margin-left"])
      : 0;

  const tableAlignRaw = (tableNode.attrs?.["data-table-align"] ?? "").toLowerCase();
  const tableAlignment =
    tableAlignRaw === "center"
      ? AlignmentType.CENTER
      : tableAlignRaw === "right"
        ? AlignmentType.RIGHT
        : AlignmentType.LEFT;

  const padVAttr = tableNode.attrs?.["data-cell-pad-v"];
  const padHAttr = tableNode.attrs?.["data-cell-pad-h"];
  const padVTwip =
    padVAttr !== undefined && padVAttr !== "" && Number.isFinite(Number(padVAttr))
      ? Math.max(0, Math.round(Number(padVAttr) * 15))
      : undefined;
  const padHTwip =
    padHAttr !== undefined && padHAttr !== "" && Number.isFinite(Number(padHAttr))
      ? Math.max(0, Math.round(Number(padHAttr) * 15))
      : undefined;

  const repeatHeader = tableNode.attrs?.["data-repeat-header"] === "true";

  const rowNodes: HtmlNode[] = [];
  for (const child of tableNode.children ?? []) {
    if (child.tag === "tr") rowNodes.push(child);
    else if (
      child.tag === "thead" ||
      child.tag === "tbody" ||
      child.tag === "tfoot"
    ) {
      for (const sub of child.children ?? []) {
        if (sub.tag === "tr") rowNodes.push(sub);
      }
    }
  }
  if (rowNodes.length === 0) return null;

  const defaultCellBorder = isBorderless
    ? { top: NO_BORDER, bottom: NO_BORDER, left: NO_BORDER, right: NO_BORDER }
    : { top: THIN_BORDER, bottom: THIN_BORDER, left: THIN_BORDER, right: THIN_BORDER };

  const effectiveTableWidthTwips =
    tableWidthPx > 0
      ? Math.round(tableWidthPx * 15)
      : Math.round((Math.max(25, Math.min(100, tableWidthPct)) / 100) * printableWidthTwips);

  const docxRows: TableRow[] = [];
  let computedColumnWidths: number[] | undefined;
  let useDxaColumns = false;

  // Check if row 0 defines exact pixel colwidths
  const firstRowCells = (rowNodes[0].children ?? []).filter(
    (c) => c.tag === "td" || c.tag === "th"
  );
  const firstRowColWidthsPx: number[] = [];
  let allFirstRowHaveColwidth = firstRowCells.length > 0;
  for (const c of firstRowCells) {
    const raw = c.attrs?.colwidth;
    if (!raw) {
      allFirstRowHaveColwidth = false;
      break;
    }
    const parts = String(raw)
      .split(",")
      .map((s) => Number(s.trim()))
      .filter((n) => Number.isFinite(n) && n > 0);
    if (parts.length === 0) {
      allFirstRowHaveColwidth = false;
      break;
    }
    firstRowColWidthsPx.push(...parts);
  }
  if (allFirstRowHaveColwidth && firstRowColWidthsPx.length > 0) {
    useDxaColumns = true;
    computedColumnWidths = firstRowColWidthsPx.map((px) => Math.round(px * 15));
  }

  for (let rIdx = 0; rIdx < rowNodes.length; rIdx++) {
    const tr = rowNodes[rIdx];
    const cellNodes = (tr.children ?? []).filter(
      (c) => c.tag === "td" || c.tag === "th"
    );
    if (cellNodes.length === 0) continue;

    const totalCols = cellNodes.reduce(
      (sum, c) => sum + Math.max(1, Number(c.attrs?.colspan ?? "1") || 1),
      0
    );
    const defaultColPct = Math.floor(100 / Math.max(1, totalCols));

    const rowColWidths: number[] = [];

    const docxCells: TableCell[] = cellNodes.map((cell) => {
      const isHeader = cell.tag === "th";
      const cellStyle: InlineRunStyle = isHeader
        ? { ...defaultStyle, bold: true }
        : defaultStyle;

      const cStyle = parseInlineStyle(cell.attrs?.style);
      const widthMatch = cStyle["width"]?.match(/^([\d.]+)%$/);
      const colspan = Math.max(1, Number(cell.attrs?.colspan ?? "1") || 1);
      const rowspan = Math.max(1, Number(cell.attrs?.rowspan ?? "1") || 1);
      const colwidthParts = cell.attrs?.colwidth
        ? String(cell.attrs.colwidth)
            .split(",")
            .map((s) => Number(s.trim()))
            .filter((n) => Number.isFinite(n) && n > 0)
        : [];
      const cellTwipsFromColwidth =
        colwidthParts.length > 0
          ? Math.round(colwidthParts.reduce((s, w) => s + w, 0) * 15)
          : 0;

      const cellWidthPct = widthMatch
        ? Math.max(1, Math.min(100, Number(widthMatch[1])))
        : defaultColPct * colspan;
      const bgHex = normalizeColorHex(cStyle["background-color"]);

      if (!useDxaColumns && rIdx === 0) {
        const perColTwip = Math.round(
          ((cellWidthPct / 100) * effectiveTableWidthTwips) / colspan
        );
        for (let k = 0; k < colspan; k++) rowColWidths.push(perColTwip);
      }

      let cellBorder: ITableCellBorders = defaultCellBorder;
      if (cell.attrs?.["data-border-sides"]) {
        try {
          const sides = JSON.parse(cell.attrs["data-border-sides"]) as Record<
            string,
            string
          >;
          cellBorder = {
            top: parseCssBorderSpec(sides.top) ?? defaultCellBorder.top,
            right: parseCssBorderSpec(sides.right) ?? defaultCellBorder.right,
            bottom: parseCssBorderSpec(sides.bottom) ?? defaultCellBorder.bottom,
            left: parseCssBorderSpec(sides.left) ?? defaultCellBorder.left,
          };
        } catch {
          // Keep default border
        }
      }

      const blocks = convertBlockNodes(cell.children ?? [], cellStyle, printableWidthTwips, true);
      const cellChildren = blocks.length > 0 ? blocks : [new Paragraph({ children: [] })];

      const defaultMargins = isBorderless
        ? {
            top: padVTwip ?? 0,
            bottom: padVTwip ?? 0,
            left: padHTwip ?? 108,
            right: padHTwip ?? 108,
          }
        : {
            top: padVTwip ?? 60,
            bottom: padVTwip ?? 60,
            left: padHTwip ?? 108,
            right: padHTwip ?? 108,
          };

      return new TableCell({
        width:
          useDxaColumns && cellTwipsFromColwidth > 0
            ? { size: cellTwipsFromColwidth, type: WidthType.DXA }
            : { size: cellWidthPct, type: WidthType.PERCENTAGE },
        columnSpan: colspan > 1 ? colspan : undefined,
        rowSpan: rowspan > 1 ? rowspan : undefined,
        verticalAlign: mapVerticalAlign(cStyle["vertical-align"]),
        borders: cellBorder,
        margins: defaultMargins,
        shading: bgHex
          ? { fill: bgHex }
          : isHeader && !isBorderless
            ? { fill: "F1F5F9" }
            : undefined,
        children: cellChildren,
      });
    });

    if (!useDxaColumns && rIdx === 0 && rowColWidths.length > 0) {
      computedColumnWidths = rowColWidths;
    }
    docxRows.push(
      new TableRow({
        tableHeader: repeatHeader && rIdx === 0 ? true : undefined,
        children: docxCells,
      })
    );
  }

  if (docxRows.length === 0) return null;

  const finalWidthTwips =
    useDxaColumns && computedColumnWidths
      ? computedColumnWidths.reduce((s, w) => s + w, 0)
      : tableWidthPx > 0
        ? Math.round(tableWidthPx * 15)
        : 0;

  return new Table({
    alignment: tableIndentPx !== 0 ? AlignmentType.LEFT : tableAlignment,
    width:
      finalWidthTwips > 0
        ? { size: finalWidthTwips, type: WidthType.DXA }
        : { size: Math.max(25, Math.min(100, tableWidthPct)), type: WidthType.PERCENTAGE },
    layout: finalWidthTwips > 0 ? TableLayoutType.FIXED : undefined,
    indent:
      tableIndentPx !== 0
        ? { size: Math.round(tableIndentPx * 15), type: WidthType.DXA }
        : undefined,
    columnWidths: computedColumnWidths,
    borders: isBorderless
      ? {
          top: NO_BORDER,
          bottom: NO_BORDER,
          left: NO_BORDER,
          right: NO_BORDER,
          insideHorizontal: NO_BORDER,
          insideVertical: NO_BORDER,
        }
      : {
          top: THIN_BORDER,
          bottom: THIN_BORDER,
          left: THIN_BORDER,
          right: THIN_BORDER,
          insideHorizontal: THIN_BORDER,
          insideVertical: THIN_BORDER,
        },
    rows: docxRows,
  });
}

function headingLevelForTag(tag: string) {
  switch (tag) {
    case "h1":
      return HeadingLevel.HEADING_1;
    case "h2":
      return HeadingLevel.HEADING_2;
    case "h3":
      return HeadingLevel.HEADING_3;
    case "h4":
      return HeadingLevel.HEADING_4;
    case "h5":
      return HeadingLevel.HEADING_5;
    case "h6":
      return HeadingLevel.HEADING_6;
    default:
      return undefined;
  }
}

function convertListNode(
  listNode: HtmlNode,
  ordered: boolean,
  defaultStyle: InlineRunStyle
): Paragraph[] {
  const out: Paragraph[] = [];
  const items = (listNode.children ?? []).filter((c) => c.tag === "li");

  items.forEach((li, index) => {
    const prefixText = ordered ? `${index + 1}. ` : "• ";
    const innerParagraphs = (li.children ?? []).filter((c) => c.tag === "p");

    if (innerParagraphs.length > 0) {
      innerParagraphs.forEach((pNode, pIdx) => {
        const style = parseInlineStyle(pNode.attrs?.style);
        const runs = collectInlineChildren(pNode.children ?? [], defaultStyle);
        out.push(
          new Paragraph({
            alignment: parseAlignment(style),
            indent: { left: convertMillimetersToTwip(7) },
            spacing: { after: 60 },
            children:
              pIdx === 0
                ? [
                    new TextRun({
                      text: prefixText,
                      font: defaultStyle.font,
                      size: defaultStyle.sizeHalfPt,
                    }),
                    ...runs,
                  ]
                : runs,
          })
        );
      });
    } else {
      const runs = collectInlineChildren(li.children ?? [], defaultStyle);
      out.push(
        new Paragraph({
          indent: { left: convertMillimetersToTwip(7) },
          spacing: { after: 60 },
          children: [
            new TextRun({
              text: prefixText,
              font: defaultStyle.font,
              size: defaultStyle.sizeHalfPt,
            }),
            ...runs,
          ],
        })
      );
    }
  });

  return out;
}

function rasterizeShapeToPng(
  shapeType: string,
  width: number,
  height: number,
  fillColor: string,
  strokeColor: string,
  strokeWidth: number,
  label: string
): Uint8Array | null {
  if (typeof document === "undefined") return null;
  try {
    const scale = 2;
    const canvas = document.createElement("canvas");
    canvas.width = Math.max(2, Math.round(width * scale));
    canvas.height = Math.max(2, Math.round(height * scale));
    const ctx = canvas.getContext("2d");
    if (!ctx) return null;
    ctx.scale(scale, scale);

    const pad = Math.max(2, strokeWidth + 1);
    const hasFill = fillColor && fillColor !== "transparent";
    ctx.strokeStyle = strokeColor || "#0F172A";
    ctx.lineWidth = Math.max(1, strokeWidth || 1.5);
    ctx.fillStyle = fillColor;

    if (shapeType === "rect" || shapeType === "textbox") {
      ctx.beginPath();
      ctx.rect(pad, pad, Math.max(4, width - pad * 2), Math.max(4, height - pad * 2));
      if (hasFill) ctx.fill();
      ctx.stroke();
    } else if (shapeType === "rounded") {
      ctx.beginPath();
      ctx.roundRect(pad, pad, Math.max(8, width - pad * 2), Math.max(8, height - pad * 2), 12);
      if (hasFill) ctx.fill();
      ctx.stroke();
    } else if (shapeType === "circle") {
      ctx.beginPath();
      ctx.ellipse(width / 2, height / 2, Math.max(4, width / 2 - pad), Math.max(4, height / 2 - pad), 0, 0, Math.PI * 2);
      if (hasFill) ctx.fill();
      ctx.stroke();
    } else if (shapeType === "arrow") {
      const headW = Math.min(28, width * 0.28);
      const midY = height / 2;
      const shaftHalf = Math.max(4, height * 0.19);
      ctx.beginPath();
      ctx.moveTo(2, midY - shaftHalf);
      ctx.lineTo(width - headW, midY - shaftHalf);
      ctx.lineTo(width - headW, 3);
      ctx.lineTo(width - 3, midY);
      ctx.lineTo(width - headW, height - 3);
      ctx.lineTo(width - headW, midY + shaftHalf);
      ctx.lineTo(2, midY + shaftHalf);
      ctx.closePath();
      if (hasFill) ctx.fill();
      ctx.stroke();
    }

    if (label) {
      ctx.fillStyle = shapeType === "arrow" && hasFill ? "#FFFFFF" : "#0F172A";
      ctx.font = `${shapeType === "textbox" ? "400" : "600"} 13px "Be Vietnam Pro", "Times New Roman", sans-serif`;
      ctx.textAlign = "center";
      ctx.textBaseline = "middle";
      ctx.fillText(label, shapeType === "arrow" ? width * 0.44 : width / 2, height / 2);
    }

    const base64 = canvas.toDataURL("image/png").split(",")[1];
    return base64 ? base64ToUint8Array(base64) : null;
  } catch {
    return null;
  }
}

function convertShapeNode(
  node: HtmlNode,
  defaultStyle: InlineRunStyle
): Paragraph | Table {
  const shapeType = node.attrs?.["data-shape-type"] ?? "rect";
  const width = Math.max(40, Math.min(640, Number(node.attrs?.["data-width"]) || 240));
  const height = Math.max(10, Math.min(360, Number(node.attrs?.["data-height"]) || 90));
  const fillColor = node.attrs?.["data-fill"] ?? "#EFF6FF";
  const strokeColor = node.attrs?.["data-stroke"] ?? "#0F172A";
  const strokeWidth = Math.max(0.5, Number(node.attrs?.["data-stroke-width"]) || 1);
  const alignRaw = (node.attrs?.["data-align"] ?? "center").toLowerCase();
  const alignment =
    alignRaw === "left"
      ? AlignmentType.LEFT
      : alignRaw === "right"
        ? AlignmentType.RIGHT
        : AlignmentType.CENTER;
  const offsetX = Number(node.attrs?.["data-offset-x"]) || 0;
  const label = node.attrs?.["data-label"] ?? "";
  const strokeHex = normalizeColorHex(strokeColor) ?? "0F172A";
  const fillHex = normalizeColorHex(fillColor);
  const lineSizeEighthPt = Math.max(4, Math.round(strokeWidth * 6));
  const leftOffsetTwip = offsetX > 0 ? Math.round(offsetX * 15) : undefined;

  if (shapeType === "line-full") {
    return new Paragraph({
      alignment,
      indent: leftOffsetTwip ? { left: leftOffsetTwip } : undefined,
      spacing: { before: 40, after: 40 },
      border: {
        bottom: {
          style: BorderStyle.SINGLE,
          size: lineSizeEighthPt,
          color: strokeHex,
          space: 1,
        },
      },
      children: [],
    });
  }

  if (shapeType === "line-short") {
    const pct = Math.max(15, Math.min(80, Math.round((width / 420) * 100)));
    return new Table({
      alignment,
      width: { size: pct, type: WidthType.PERCENTAGE },
      borders: {
        top: NO_BORDER,
        bottom: NO_BORDER,
        left: NO_BORDER,
        right: NO_BORDER,
        insideHorizontal: NO_BORDER,
        insideVertical: NO_BORDER,
      },
      rows: [
        new TableRow({
          children: [
            new TableCell({
              width: { size: 100, type: WidthType.PERCENTAGE },
              borders: {
                top: NO_BORDER,
                left: NO_BORDER,
                right: NO_BORDER,
                bottom: {
                  style: BorderStyle.SINGLE,
                  size: lineSizeEighthPt,
                  color: strokeHex,
                },
              },
              margins: { top: 0, bottom: 0, left: 0, right: 0 },
              children: [new Paragraph({ spacing: { after: 0, line: 80 }, children: [] })],
            }),
          ],
        }),
      ],
    });
  }

  const pngBytes = rasterizeShapeToPng(shapeType, width, height, fillColor, strokeColor, strokeWidth, label);
  if (pngBytes) {
    return new Paragraph({
      alignment,
      indent: leftOffsetTwip ? { left: leftOffsetTwip } : undefined,
      spacing: { before: 80, after: 80 },
      children: [new ImageRun({ data: pngBytes, transformation: { width, height } })],
    });
  }

  const shapeBorder = { style: BorderStyle.SINGLE, size: lineSizeEighthPt, color: strokeHex };
  return new Table({
    alignment,
    width: { size: Math.max(25, Math.min(100, Math.round((width / 560) * 100))), type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: 100, type: WidthType.PERCENTAGE },
            borders: { top: shapeBorder, bottom: shapeBorder, left: shapeBorder, right: shapeBorder },
            shading: fillHex ? { fill: fillHex } : undefined,
            margins: { top: 100, bottom: 100, left: 120, right: 120 },
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [new TextRun({ text: label || shapeType, font: defaultStyle.font, size: defaultStyle.sizeHalfPt })],
              }),
            ],
          }),
        ],
      }),
    ],
  });
}

function mapDocxTabStops(rawAttr?: string) {
  if (!rawAttr) return undefined;
  try {
    const parsed = JSON.parse(rawAttr) as TabStopDef[];
    if (!Array.isArray(parsed) || parsed.length === 0) return undefined;
    return parsed.map((stop) => ({
      type:
        stop.align === "center"
          ? TabStopType.CENTER
          : stop.align === "right"
            ? TabStopType.RIGHT
            : TabStopType.LEFT,
      position: convertMillimetersToTwip(stop.posCm * 10),
      leader:
        stop.leader === "dot"
          ? LeaderType.DOT
          : stop.leader === "underscore"
            ? LeaderType.UNDERSCORE
            : stop.leader === "dash"
              ? LeaderType.HYPHEN
              : LeaderType.NONE,
    }));
  } catch {
    return undefined;
  }
}

function parseLineSpacing(raw?: string): {
  line: number;
  lineRule: (typeof LineRuleType)[keyof typeof LineRuleType];
} | undefined {
  if (!raw) return undefined;
  const trimmed = raw.trim().toLowerCase();
  if (trimmed.endsWith("pt")) {
    const pt = parseFloat(trimmed);
    if (Number.isFinite(pt) && pt > 0) {
      return { line: Math.round(pt * 20), lineRule: LineRuleType.EXACT };
    }
  }
  const num = Number(trimmed);
  if (Number.isFinite(num) && num >= 0.8 && num <= 3.5) {
    return { line: Math.round(num * 240), lineRule: LineRuleType.AUTO };
  }
  return undefined;
}

function convertBlockNodes(
  nodes: HtmlNode[],
  defaultStyle: InlineRunStyle,
  printableWidthTwips: number,
  inTableCell = false
): Array<Paragraph | Table> {
  const blocks: Array<Paragraph | Table> = [];

  for (const node of nodes) {
    if (node.type === "text") {
      const text = normalizeExportText(node.text ?? "").trim();
      if (!text) continue;
      blocks.push(
        new Paragraph({
          spacing: { after: inTableCell ? 0 : 80 },
          children: [new TextRun({ text, font: defaultStyle.font, size: defaultStyle.sizeHalfPt, bold: defaultStyle.bold })],
        })
      );
      continue;
    }

    const tag = node.tag ?? "";
    const style = parseInlineStyle(node.attrs?.style);

    if (tag === "div" && node.attrs?.["data-page-break"] === "true") {
      blocks.push(new Paragraph({ pageBreakBefore: true, children: [] }));
      continue;
    }

    if (tag === "div" && node.attrs?.["data-docx-shape"] === "true") {
      blocks.push(convertShapeNode(node, defaultStyle));
      continue;
    }

    if (tag === "table") {
      const tbl = convertTableNode(node, defaultStyle, printableWidthTwips);
      if (tbl) blocks.push(tbl);
      continue;
    }

    if (tag === "ul" || tag === "ol") {
      blocks.push(...convertListNode(node, tag === "ol", defaultStyle));
      continue;
    }

    if (tag === "hr") {
      blocks.push(
        new Paragraph({
          border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "CBD5E1", space: 4 } },
          spacing: { before: 120, after: 120 },
          children: [],
        })
      );
      continue;
    }

    if (tag === "blockquote") {
      blocks.push(
        ...convertBlockNodes(
          node.children ?? [],
          { ...defaultStyle, italics: true, color: "475569" },
          printableWidthTwips,
          inTableCell
        )
      );
      continue;
    }

    if (tag === "img") {
      const widthPx =
        Number(node.attrs?.["data-width-px"]) ||
        (style["width"]?.endsWith("px") ? parseFloat(style["width"]) : undefined);
      const heightPx =
        Number(node.attrs?.["data-height-px"]) ||
        (style["height"]?.endsWith("px") ? parseFloat(style["height"]) : undefined);
      const imgRun = buildImageRunFromSrc(node.attrs?.src ?? "", widthPx, heightPx);
      if (imgRun) {
        const alignRaw = node.attrs?.["data-align"] ?? "left";
        blocks.push(
          new Paragraph({
            alignment:
              alignRaw === "center"
                ? AlignmentType.CENTER
                : alignRaw === "right"
                  ? AlignmentType.RIGHT
                  : AlignmentType.LEFT,
            children: [imgRun],
          })
        );
        if (node.attrs?.["data-caption"]) {
          blocks.push(
            new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [new TextRun({ text: node.attrs["data-caption"], italics: true, size: 22, color: "475569" })],
            })
          );
        }
      }
      continue;
    }

    const heading = headingLevelForTag(tag);
    if (heading || tag === "p" || tag === "div") {
      const localStyle: InlineRunStyle = {
        ...defaultStyle,
        bold: heading ? true : defaultStyle.bold,
        color: normalizeColorHex(style["color"]) ?? defaultStyle.color,
        font: cleanFontFamily(style["font-family"]) ?? defaultStyle.font,
        sizeHalfPt: parseFontSizeHalfPt(style["font-size"]) ?? defaultStyle.sizeHalfPt,
      };
      const rawTextIndent = parseLengthTwip(style["text-indent"]);
      const leftTwip = parseLengthTwip(style["margin-left"]);
      const rightTwip = parseLengthTwip(style["margin-right"]);
      const beforeTwip = parseLengthTwip(style["margin-top"]);
      const afterTwip = parseLengthTwip(style["margin-bottom"]);
      const lineSpacing = parseLineSpacing(style["line-height"]);
      const bgHex = normalizeColorHex(style["background-color"]);
      const borderPreset = node.attrs?.["data-border-preset"];
      const tabStops = mapDocxTabStops(node.attrs?.["data-tab-stops"]);

      blocks.push(
        new Paragraph({
          heading,
          alignment: parseAlignment(style),
          indent:
            rawTextIndent || leftTwip || rightTwip
              ? {
                  firstLine: rawTextIndent && rawTextIndent > 0 ? rawTextIndent : undefined,
                  hanging: rawTextIndent && rawTextIndent < 0 ? Math.abs(rawTextIndent) : undefined,
                  left: leftTwip && leftTwip > 0 ? leftTwip : undefined,
                  right: rightTwip && rightTwip > 0 ? rightTwip : undefined,
                }
              : undefined,
          spacing: {
            before: beforeTwip !== undefined && beforeTwip > 0 ? beforeTwip : undefined,
            after:
              afterTwip !== undefined
                ? Math.max(0, afterTwip)
                : inTableCell
                  ? 0
                  : 80,
            ...(lineSpacing ? { line: lineSpacing.line, lineRule: lineSpacing.lineRule } : {}),
          },
          shading: bgHex ? { fill: bgHex } : undefined,
          border:
            borderPreset === "bottom"
              ? { bottom: { style: BorderStyle.SINGLE, size: 8, color: "0F172A", space: 3 } }
              : borderPreset === "box"
                ? {
                    top: THIN_BORDER,
                    bottom: THIN_BORDER,
                    left: THIN_BORDER,
                    right: THIN_BORDER,
                  }
                : borderPreset === "left"
                  ? { left: { style: BorderStyle.SINGLE, size: 18, color: "2563EB", space: 8 } }
                  : undefined,
          tabStops,
          children: collectInlineChildren(node.children ?? [], localStyle),
        })
      );
      continue;
    }

    blocks.push(...convertBlockNodes(node.children ?? [], defaultStyle, printableWidthTwips, inTableCell));
  }

  return blocks;
}

function buildHeaderFooterParagraph(
  text: string,
  includePageNum: boolean,
  config: DocxDocumentConfig
): Paragraph {
  const align =
    config.pageNumberAlign === "left"
      ? AlignmentType.LEFT
      : config.pageNumberAlign === "right"
        ? AlignmentType.RIGHT
        : AlignmentType.CENTER;
  const children: TextRun[] = [];
  if (text) {
    children.push(
      new TextRun({ text: includePageNum ? `${text}   ` : text, size: 20, color: "475569" })
    );
  }
  if (includePageNum) {
    if (config.pageNumberFormat === "page-of-total") {
      children.push(new TextRun({ text: "Trang ", size: 20, color: "475569" }));
      children.push(new TextRun({ children: [PageNumber.CURRENT], size: 20, color: "475569" }));
      children.push(new TextRun({ text: " / ", size: 20, color: "475569" }));
      children.push(new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 20, color: "475569" }));
    } else {
      children.push(new TextRun({ children: [PageNumber.CURRENT], size: 20, color: "475569" }));
    }
  }
  return new Paragraph({ alignment: align, children });
}

export async function exportHtmlToDocxBytes(
  html: string,
  options: DocxExportOptions = {}
): Promise<Uint8Array> {
  const config: DocxDocumentConfig = options.config ?? {
    ...DEFAULT_DOCX_CONFIG,
    margins: options.margins ?? DEFAULT_PAGE_MARGINS,
  };
  const margins = options.margins ?? config.margins;
  const defaultFont = options.defaultFont ?? config.defaultFont ?? "Times New Roman";
  const defaultFontSizePt = options.defaultFontSizePt ?? config.defaultFontSizePt ?? 13;

  const dims = getPaperDimensionsMm(config.paperSize, "portrait", config.customPaperMm);
  const actualOrientationWidthMm =
    config.orientation === "landscape" ? dims.height : dims.width;
  const printableWidthTwips = Math.max(
    1440,
    convertMillimetersToTwip(actualOrientationWidthMm - margins.left - margins.right)
  );

  const nodes = parseHtmlFragment(html);
  const children = convertBlockNodes(
    nodes,
    {
      font: defaultFont,
      sizeHalfPt: defaultFontSizePt * 2,
    },
    printableWidthTwips
  );

  const hasHeader =
    Boolean(config.headerText) ||
    (config.pageNumberEnabled && config.pageNumberPosition === "top");
  const hasFooter =
    Boolean(config.footerText) ||
    (config.pageNumberEnabled && config.pageNumberPosition === "bottom");

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: {
            font: defaultFont,
            size: defaultFontSizePt * 2,
          },
        },
      },
    },
    sections: [
      {
        properties: {
          titlePage: config.differentFirstPage,
          column: config.columns > 1 ? { count: config.columns } : undefined,
          page: {
            size: {
              width: convertMillimetersToTwip(dims.width),
              height: convertMillimetersToTwip(dims.height),
              orientation:
                config.orientation === "landscape"
                  ? PageOrientation.LANDSCAPE
                  : PageOrientation.PORTRAIT,
            },
            margin: {
              top: convertMillimetersToTwip(margins.top),
              bottom: convertMillimetersToTwip(margins.bottom),
              left: convertMillimetersToTwip(margins.left),
              right: convertMillimetersToTwip(margins.right),
              ...(margins.header !== undefined
                ? { header: convertMillimetersToTwip(margins.header) }
                : {}),
              ...(margins.footer !== undefined
                ? { footer: convertMillimetersToTwip(margins.footer) }
                : {}),
            },
          },
        },
        headers: hasHeader
          ? {
              default: new Header({
                children: [
                  buildHeaderFooterParagraph(
                    config.headerText,
                    config.pageNumberEnabled && config.pageNumberPosition === "top",
                    config
                  ),
                ],
              }),
              ...(config.differentFirstPage
                ? { first: new Header({ children: [new Paragraph({ children: [] })] }) }
                : {}),
            }
          : undefined,
        footers: hasFooter
          ? {
              default: new Footer({
                children: [
                  buildHeaderFooterParagraph(
                    config.footerText,
                    config.pageNumberEnabled && config.pageNumberPosition === "bottom",
                    config
                  ),
                ],
              }),
              ...(config.differentFirstPage
                ? { first: new Footer({ children: [new Paragraph({ children: [] })] }) }
                : {}),
            }
          : undefined,
        children: children.length > 0 ? children : [new Paragraph({ children: [] })],
      },
    ],
  });

  const base64 = await Packer.toBase64String(doc);
  return base64ToUint8Array(base64);
}
