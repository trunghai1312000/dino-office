import {
  splitLineIntoCells,
  type PdfPageLine,
} from "@/modules/pdf/features/pdfConvertEngine";

/**
 * Pure TS structured layout analyzer for Vietnamese & standard office PDFs.
 * Converts visual PDF lines (digital or OCR) into semantic Word blocks:
 * - 2-column borderless administrative header (`Cơ quan / Quốc hiệu - Tiêu ngữ`)
 * - Centered document title + subtitle
 * - Hierarchical headings (Level 1 / 2 / 3)
 * - Indented bullet / lettered list items
 * - Multi-row tables with proportional column widths
 * - Merged wrapped body paragraphs with justify & first-line indent detection
 * - 2-column borderless signature / `Nơi nhận` block
 */

export type StructuredDocBlock =
  | { kind: "header-two-col"; leftLines: string[]; rightLines: string[] }
  | { kind: "doc-title"; text: string; subtitle?: string }
  | { kind: "heading"; level: 1 | 2 | 3; text: string; fontSize: number }
  | { kind: "list-item"; marker: string; text: string; level: 0 | 1 }
  | {
      kind: "table";
      rows: string[][];
      colWeightPcts: number[];
      borderless?: boolean;
    }
  | {
      kind: "paragraph";
      text: string;
      align: "left" | "center" | "right" | "justify";
      firstLineIndent: boolean;
      fontSize: number;
    }
  | { kind: "signature-two-col"; leftLines: string[]; rightLines: string[] };

export interface LayoutAnalyzeOptions {
  isFirstPage?: boolean;
  isLastPage?: boolean;
}

const DOC_TITLE_RE =
  /^(BÁO CÁO|QUYẾT ĐỊNH|TỜ TRÌNH|BIÊN BẢN|CÔNG VĂN|THÔNG BÁO|KẾ HOẠCH|CHƯƠNG TRÌNH|BẢN KIỂM ĐIỂM|GIẤY MỜI|GIẤY XÁC NHẬN|ĐƠN XIN|HỢP ĐỒNG|PHỤ LỤC|NGHỊ QUYẾT|CHỈ THỊ)\b/i;
const HEADER_CUE_RE =
  /CỘNG\s+H[ÒO]A|ĐỘC\s+LẬP|ĐẢNG\s+CỘNG\s+SẢN|ĐẢNG\s+BỘ|CHI\s+BỘ|ỦY\s+BAN|SỐ\s*:|SÔ\s*:/i;
const SIGNATURE_CUE_RE =
  /NƠI\s+NHẬN|NGƯỜI\s+BÁO\s+CÁO|NGƯỜI\s+LẬP|NGƯỜI\s+VIẾT|THỦ\s+TRƯỞNG|GIÁM\s+ĐỐC|TRƯỞNG\s+PHÒNG|TM\.|KT\.|CHỦ\s+TỊCH|XÁC\s+NHẬN/i;

const H1_RE =
  /^(?:PHẦN\s+(?:THỨ\s+)?[IVX\d]+|CHƯƠNG\s+[IVX\d]+|[IVX]+\.\s+\S|[A-Z]\.\s+\S)/;
const H2_RE = /^(?:Điều\s+\d+\.?|\d+\.\s+\S)/;
const H3_RE = /^\d+\.\d+(?:\.\d+)?\.?\s+\S/;
const LIST_ITEM_RE = /^([-+•–—]|[a-zđ]\)|\d+\))\s+(.+)$/i;

function lineBounds(line: PdfPageLine): { x0: number; x1: number } {
  if (line.spans.length === 0) return { x0: 0, x1: 0 };
  let x0 = Infinity;
  let x1 = -Infinity;
  for (const sp of line.spans) {
    if (sp.x < x0) x0 = sp.x;
    if (sp.x + sp.width > x1) x1 = sp.x + sp.width;
  }
  return { x0: Number.isFinite(x0) ? x0 : 0, x1: Number.isFinite(x1) ? x1 : 0 };
}

function isUpperCaseLine(text: string): boolean {
  const letters = text.replace(/[^\p{L}]/gu, "");
  if (letters.length < 3) return false;
  return letters === letters.toUpperCase();
}

function computeMedian(nums: number[], fallback: number): number {
  if (nums.length === 0) return fallback;
  const sorted = [...nums].sort((a, b) => a - b);
  return sorted[Math.floor(sorted.length / 2)] ?? fallback;
}

function computeColWeightPcts(rows: string[][], colCount: number): number[] {
  const maxLens = Array(colCount).fill(4) as number[];
  for (const row of rows) {
    for (let c = 0; c < colCount; c++) {
      const len = (row[c] ?? "").length;
      if (len > maxLens[c]!) maxLens[c] = Math.min(48, len);
    }
  }
  const sum = maxLens.reduce((a, b) => a + b, 0) || colCount;
  const raw = maxLens.map((l) => Math.max(8, Math.round((l / sum) * 100)));
  const total = raw.reduce((a, b) => a + b, 0);
  if (total !== 100 && raw.length > 0) {
    raw[raw.length - 1] = Math.max(5, raw[raw.length - 1]! + (100 - total));
  }
  return raw;
}

function splitTwoColumns(
  zoneLines: PdfPageLine[],
  pageWidthPt: number
): { leftLines: string[]; rightLines: string[] } | null {
  const midX = pageWidthPt * 0.45;
  const leftLines: string[] = [];
  const rightLines: string[] = [];
  let multiColCount = 0;

  for (const line of zoneLines) {
    const cells = splitLineIntoCells(line);
    if (cells.length >= 2) {
      multiColCount += 1;
      const leftPart: string[] = [];
      const rightPart: string[] = [];
      for (const sp of line.spans) {
        if (sp.x < midX) leftPart.push(sp.str.trim());
        else rightPart.push(sp.str.trim());
      }
      if (leftPart.length > 0 && rightPart.length > 0) {
        leftLines.push(leftPart.join(" "));
        rightLines.push(rightPart.join(" "));
      } else {
        leftLines.push(cells[0]!);
        rightLines.push(cells.slice(1).join(" "));
      }
    } else {
      const { x0, x1 } = lineBounds(line);
      const center = (x0 + x1) / 2;
      if (center >= pageWidthPt * 0.52) {
        rightLines.push(line.text);
      } else if (center <= pageWidthPt * 0.46) {
        leftLines.push(line.text);
      } else {
        return null; // Full-width centered line interrupts a 2-column block
      }
    }
  }

  if (leftLines.length === 0 || rightLines.length === 0) return null;
  if (multiColCount === 0 && zoneLines.length < 2) return null;
  return { leftLines, rightLines };
}

function isStampNoiseFragment(text: string): boolean {
  const clean = text.trim();
  if (!clean) return true;
  // Tiny garbled fragments inside the right signature block (e.g. "NH 8", "P1", "/.")
  if (clean.length <= 5 && /[0-9]/.test(clean) && !/^(19|20)\d{2}$/.test(clean)) {
    return true;
  }
  if (clean.length <= 3 && /^[^a-zA-ZÀ-ỹ0-9]+$/.test(clean)) {
    return true;
  }
  return false;
}

function splitSignatureColumns(
  zoneLines: PdfPageLine[],
  pageWidthPt: number
): { leftLines: string[]; rightLines: string[] } | null {
  const splitX = pageWidthPt * 0.46;
  const leftLines: string[] = [];
  const rightRaw: string[] = [];

  for (const line of zoneLines) {
    const leftParts: string[] = [];
    const rightParts: string[] = [];
    for (const sp of line.spans) {
      const t = sp.str.trim();
      if (!t) continue;
      if (sp.x < splitX) leftParts.push(t);
      else rightParts.push(t);
    }
    if (leftParts.length > 0) leftLines.push(leftParts.join(" "));
    if (rightParts.length > 0) rightRaw.push(rightParts.join(" "));
  }

  // Strip stray red-stamp fragments sitting between the signer title and signer name
  const rightLines = rightRaw.filter((line, idx) => {
    const isMiddle = idx > 0 && idx < rightRaw.length - 1;
    if (isMiddle && isStampNoiseFragment(line)) return false;
    if (idx === rightRaw.length - 1 && isStampNoiseFragment(line) && rightRaw.length > 1) {
      return false;
    }
    return true;
  });

  if (leftLines.length === 0 && rightLines.length === 0) return null;
  if (rightLines.length === 0) return null;
  return { leftLines, rightLines };
}

export function analyzePageLayout(
  lines: PdfPageLine[],
  pageWidthPt: number,
  pageHeightPt: number,
  opts: LayoutAnalyzeOptions = {}
): StructuredDocBlock[] {
  if (lines.length === 0) return [];

  const bodyFontSize = computeMedian(
    lines.map((l) => l.fontSize),
    12
  );
  const boundsList = lines.map(lineBounds);
  const bodyLeftX = computeMedian(
    boundsList.map((b) => b.x0),
    56
  );
  const bodyRightX = Math.max(
    bodyLeftX + 120,
    ...boundsList.map((b) => b.x1)
  );
  const contentWidth = Math.max(120, bodyRightX - bodyLeftX);
  const pageCenterX = pageWidthPt / 2;

  let startIdx = 0;
  let endIdx = lines.length;
  const headerBlocks: StructuredDocBlock[] = [];
  const footerBlocks: StructuredDocBlock[] = [];

  // 1. Detect 2-column administrative header on top 24% of page 1
  if (opts.isFirstPage) {
    const topThresholdY = pageHeightPt * 0.76;
    let headerEnd = 0;
    while (headerEnd < lines.length && headerEnd < 7) {
      const l = lines[headerEnd]!;
      if (l.y < topThresholdY) break;
      // Stop right before centered doc title
      if (DOC_TITLE_RE.test(l.text) && isUpperCaseLine(l.text) && headerEnd >= 1) {
        break;
      }
      headerEnd += 1;
    }
    if (headerEnd >= 2) {
      const slice = lines.slice(0, headerEnd);
      const hasCue = slice.some((l) => HEADER_CUE_RE.test(l.text));
      const hasMulti = slice.some((l) => splitLineIntoCells(l).length >= 2);
      if (hasCue || hasMulti) {
        const twoCol = splitTwoColumns(slice, pageWidthPt);
        if (twoCol) {
          headerBlocks.push({
            kind: "header-two-col",
            leftLines: twoCol.leftLines,
            rightLines: twoCol.rightLines,
          });
          startIdx = headerEnd;
        }
      }
    }
  }

  // 2. Detect 2-column signature / Nơi nhận block in the bottom 55% of the last page
  if (opts.isLastPage && endIdx - startIdx >= 2) {
    const bottomThresholdY = pageHeightPt * 0.55;
    let sigStart = -1;
    const scanFrom = Math.max(startIdx, endIdx - 12);
    for (let i = scanFrom; i < endIdx; i++) {
      const l = lines[i]!;
      if (l.y > bottomThresholdY) continue;
      if (SIGNATURE_CUE_RE.test(l.text)) {
        sigStart = i;
        break;
      }
    }
    if (sigStart >= startIdx && endIdx - sigStart >= 2) {
      const slice = lines.slice(sigStart, endIdx);
      const sigCols = splitSignatureColumns(slice, pageWidthPt);
      if (sigCols) {
        footerBlocks.push({
          kind: "signature-two-col",
          leftLines: sigCols.leftLines,
          rightLines: sigCols.rightLines,
        });
        endIdx = sigStart;
      }
    }
  }

  const bodyLines = lines.slice(startIdx, endIdx);
  const blocks: StructuredDocBlock[] = [...headerBlocks];

  const isCenteredLine = (line: PdfPageLine): boolean => {
    const { x0, x1 } = lineBounds(line);
    const w = x1 - x0;
    if (w >= contentWidth * 0.88) return false;
    const center = (x0 + x1) / 2;
    return Math.abs(center - pageCenterX) <= pageWidthPt * 0.08 && x0 > bodyLeftX + 18;
  };

  let tableBuf: string[][] = [];
  let paraBuf: {
    text: string;
    lastLineY: number;
    lastLineX1: number;
    fontSize: number;
    firstLineIndent: boolean;
    align: "left" | "center" | "right" | "justify";
  } | null = null;

  const flushTable = () => {
    if (tableBuf.length === 0) return;
    if (tableBuf.length >= 2) {
      const colCount = Math.max(...tableBuf.map((r) => r.length));
      const normalized = tableBuf.map((r) => {
        const copy = [...r];
        while (copy.length < colCount) copy.push("");
        return copy;
      });
      blocks.push({
        kind: "table",
        rows: normalized,
        colWeightPcts: computeColWeightPcts(normalized, colCount),
      });
    } else {
      blocks.push({
        kind: "paragraph",
        text: tableBuf[0]!.join("    "),
        align: "left",
        firstLineIndent: false,
        fontSize: bodyFontSize,
      });
    }
    tableBuf = [];
  };

  const flushPara = () => {
    if (!paraBuf) return;
    blocks.push({
      kind: "paragraph",
      text: paraBuf.text.replace(/\s+/g, " ").trim(),
      align: paraBuf.align,
      firstLineIndent: paraBuf.firstLineIndent,
      fontSize: paraBuf.fontSize,
    });
    paraBuf = null;
  };

  for (let i = 0; i < bodyLines.length; i++) {
    const line = bodyLines[i]!;
    const text = line.text.trim();
    if (!text) continue;

    const { x0, x1 } = lineBounds(line);
    const cells = splitLineIntoCells(line);

    // A. Multi-column row -> accumulate table
    if (cells.length >= 2) {
      flushPara();
      tableBuf.push(cells);
      continue;
    }
    flushTable();

    // B. Document title + multi-line centered subtitle (up to 4 lines)
    if (
      opts.isFirstPage &&
      blocks.filter((b) => b.kind === "doc-title").length === 0 &&
      DOC_TITLE_RE.test(text) &&
      (isCenteredLine(line) || isUpperCaseLine(text))
    ) {
      flushPara();
      const subtitleParts: string[] = [];
      let prevLineY = line.y;
      let prevFontSize = line.fontSize;
      for (let k = 1; k <= 4 && i + 1 < bodyLines.length; k++) {
        const next = bodyLines[i + 1]!;
        const nextText = next.text.trim();
        if (!nextText) break;
        if (splitLineIntoCells(next).length >= 2) break;
        if (H1_RE.test(nextText) || H2_RE.test(nextText) || H3_RE.test(nextText)) break;
        if (LIST_ITEM_RE.test(nextText)) break;
        if (/^(Thực hiện|Căn cứ|Kính gửi|Xét đề nghị|Theo đề nghị)/i.test(nextText)) break;
        const vGap = prevLineY - next.y;
        if (vGap > Math.max(14, prevFontSize * 2.2)) break;
        const { x0: nx0, x1: nx1 } = lineBounds(next);
        const nextIsShortOrCentered =
          isCenteredLine(next) || (nx0 > bodyLeftX + 12 && nx1 < bodyRightX - 8) || nextText.length <= 95;
        if (!nextIsShortOrCentered) break;
        subtitleParts.push(nextText);
        prevLineY = next.y;
        prevFontSize = next.fontSize;
        i += 1;
      }
      blocks.push({
        kind: "doc-title",
        text,
        subtitle: subtitleParts.length > 0 ? subtitleParts.join(" ") : undefined,
      });
      continue;
    }

    // C. Vietnamese outline headings (check H3 before H2 so `1.1.` matches L3!)
    const startsWithLower = /^\p{Ll}/u.test(text);
    const endsWithCommaOrSemi = /[,;]$/.test(text);
    const isLikelyBodyContinuation =
      paraBuf !== null &&
      paraBuf.lastLineY - line.y > 0 &&
      paraBuf.lastLineY - line.y <= Math.max(10, paraBuf.fontSize * 1.9) &&
      paraBuf.lastLineX1 >= bodyRightX - contentWidth * 0.16 &&
      !/[:!?]$/.test(paraBuf.text);

    if (H3_RE.test(text) && text.length <= 140 && !endsWithCommaOrSemi) {
      flushPara();
      blocks.push({ kind: "heading", level: 3, text, fontSize: line.fontSize });
      continue;
    }
    if (H1_RE.test(text) && text.length <= 140 && !endsWithCommaOrSemi) {
      flushPara();
      blocks.push({ kind: "heading", level: 1, text, fontSize: line.fontSize });
      continue;
    }
    if (H2_RE.test(text) && text.length <= 110 && !/[.,;]$/.test(text)) {
      flushPara();
      blocks.push({ kind: "heading", level: 2, text, fontSize: line.fontSize });
      continue;
    }
    if (
      !isLikelyBodyContinuation &&
      !startsWithLower &&
      !endsWithCommaOrSemi &&
      line.fontSize >= bodyFontSize * 1.42 &&
      text.length <= 90 &&
      /^[A-ZĐ0-9]/u.test(text)
    ) {
      flushPara();
      blocks.push({
        kind: "heading",
        level: line.fontSize >= bodyFontSize * 1.6 ? 1 : 2,
        text,
        fontSize: line.fontSize,
      });
      continue;
    }

    // D. List item (`- `, `+ `, `• `, `a) `, `1) `)
    const listMatch = text.match(LIST_ITEM_RE);
    if (listMatch) {
      flushPara();
      const marker = listMatch[1]!;
      const body = listMatch[2]!.trim();
      const isSub = /^[a-zđ]\)|\d+\)|[+o]/i.test(marker);
      blocks.push({
        kind: "list-item",
        marker,
        text: body,
        level: isSub ? 1 : 0,
      });
      continue;
    }

    // E. Regular paragraph (with smart wrapped-line merging)
    const isIndented = x0 - bodyLeftX >= 14 && !isCenteredLine(line);
    const centered = isCenteredLine(line);
    const isRight =
      !centered && x0 >= pageWidthPt * 0.56 && x1 >= bodyRightX - 24;

    if (
      paraBuf &&
      !centered &&
      !isRight &&
      !isIndented &&
      paraBuf.align !== "center" &&
      paraBuf.align !== "right"
    ) {
      const vGap = paraBuf.lastLineY - line.y;
      const lineStep = Math.max(10, paraBuf.fontSize * 1.85);
      const prevReachedRightEdge = paraBuf.lastLineX1 >= bodyRightX - contentWidth * 0.16;
      const prevEndedHard = /[:!?]$/.test(paraBuf.text);
      if (vGap > 0 && vGap <= lineStep && prevReachedRightEdge && !prevEndedHard) {
        paraBuf.text += ` ${text}`;
        paraBuf.lastLineY = line.y;
        paraBuf.lastLineX1 = Math.max(paraBuf.lastLineX1, x1);
        paraBuf.align = "justify";
        continue;
      }
    }

    flushPara();
    paraBuf = {
      text,
      lastLineY: line.y,
      lastLineX1: x1,
      fontSize: line.fontSize,
      firstLineIndent: isIndented,
      align: centered
        ? "center"
        : isRight
          ? "right"
          : x1 >= bodyRightX - contentWidth * 0.12
            ? "justify"
            : "left",
    };
  }

  flushTable();
  flushPara();
  blocks.push(...footerBlocks);
  return blocks;
}
