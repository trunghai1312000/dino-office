import {
  AlignmentType,
  BorderStyle,
  Document,
  HeadingLevel,
  ImageRun,
  Packer,
  Paragraph,
  ShadingType,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
} from "docx";
import type * as pdfjsLib from "pdfjs-dist";
import {
  analyzePageLayout,
  type StructuredDocBlock,
} from "@/modules/pdf/features/pdfLayoutAnalyzer";
import {
  createOfflineOcrSession,
  renderPdfPageToCanvas,
  type OfflineOcrSession,
  type PdfOcrLang,
} from "@/modules/pdf/features/pdfOcrEngine";
import {
  createPaddleOcrSession,
  isPaddleOcrAvailable,
  type PaddleOcrSession,
} from "@/modules/pdf/features/pdfPaddleOcrEngine";
import { postProcessPageLines } from "@/modules/pdf/features/viPostProcessor";
import {
  loadLocalAiConfig,
  polishVietnameseOcrWithLocalAi,
} from "@/services/localAiService";

/**
 * Phase 3A (Chặng 1 A+B) — 100% offline PDF → Word (.docx) & Excel (.xlsx).
 * - Digital PDFs: extracts vector text directly + full structured layout analysis.
 * - Scanned/sparse PDFs (< 15 chars): runs PaddleOCR v5 Det + VieSVTR Vietnamese
 *   CTC Rec (ONNX, 0 Python, 0 CDN), automatically falling back to Tesseract.js.
 * - Post-OCR: normalizes Vietnamese diacritics & applies conservative spell repair.
 * - Layout: emits borderless 2-column headers/signatures, centered title, Heading 1-3,
 *   merged justified paragraphs, hanging-indent lists, and proportional tables.
 */

export interface PdfTextSpan {
  str: string;
  x: number;
  y: number;
  width: number;
  height: number;
}

export interface PdfPageLine {
  y: number;
  fontSize: number;
  spans: PdfTextSpan[];
  text: string;
}

export type PdfOcrEngineChoice = "auto" | "paddle" | "tesseract";

export interface PdfConvertProgress {
  page: number;
  total: number;
  stage: string;
  percent: number;
}

export interface PdfConvertStats {
  totalPages: number;
  digitalPages: number;
  ocrPages: number;
  imageFallbackPages: number;
  emptyPages: number;
  ocrEngineUsed?: "paddle" | "tesseract";
}

export interface PdfConvertOptions {
  pageNumbers?: number[];
  mergeSheets?: boolean;
  enableOcr?: boolean;
  forceOcr?: boolean;
  ocrLang?: PdfOcrLang;
  ocrEngine?: PdfOcrEngineChoice;
  enablePostProcess?: boolean;
  enableAiPolish?: boolean;
  embedScanImageFallback?: boolean;
  /** Optional deterministic runner used by automated unit tests */
  ocrRunner?: (
    pageNumber: number,
    widthPt: number,
    heightPt: number
  ) => Promise<PdfPageLine[]>;
  onProgress?: (progress: PdfConvertProgress) => void;
}

interface ExtractedConvertedPage {
  pageNumber: number;
  widthPt: number;
  heightPt: number;
  lines: PdfPageLine[];
  fallbackImage?: {
    bytes: Uint8Array;
    widthPx: number;
    heightPx: number;
  };
  source: "digital" | "ocr" | "image" | "empty";
}

export async function extractPdfPageLines(
  pdfDoc: pdfjsLib.PDFDocumentProxy,
  pageNumber: number
): Promise<PdfPageLine[]> {
  const page = await pdfDoc.getPage(pageNumber);
  const content = await page.getTextContent();

  const rawSpans: PdfTextSpan[] = [];
  for (const item of content.items) {
    if (!("str" in item)) continue;
    const str = item.str;
    if (!str || !str.trim()) continue;
    const tx = item.transform ?? [12, 0, 0, 12, 0, 0];
    const x = Number(tx[4]) || 0;
    const y = Number(tx[5]) || 0;
    const height = Math.max(
      6,
      Math.abs(Number(item.height) || Number(tx[3]) || Number(tx[0]) || 11)
    );
    const width = Math.max(2, Number(item.width) || str.length * height * 0.5);
    rawSpans.push({ str, x, y, width, height });
  }

  if (rawSpans.length === 0) return [];

  rawSpans.sort((a, b) => b.y - a.y || a.x - b.x);

  const lines: PdfPageLine[] = [];
  for (const sp of rawSpans) {
    const last = lines[lines.length - 1];
    const tol = last ? Math.max(3, last.fontSize * 0.45) : 4;
    if (last && Math.abs(last.y - sp.y) <= tol) {
      last.spans.push(sp);
      last.fontSize = Math.max(last.fontSize, sp.height);
    } else {
      lines.push({ y: sp.y, fontSize: sp.height, spans: [sp], text: "" });
    }
  }

  for (const line of lines) {
    line.spans.sort((a, b) => a.x - b.x);
    let text = "";
    for (let i = 0; i < line.spans.length; i++) {
      const cur = line.spans[i]!;
      if (i > 0) {
        const prev = line.spans[i - 1]!;
        const gap = cur.x - (prev.x + prev.width);
        if (gap > Math.max(1.5, line.fontSize * 0.18)) {
          text += " ";
        }
      }
      text += cur.str;
    }
    line.text = text.replace(/\s+/g, " ").trim();
  }

  return lines.filter((l) => l.text.length > 0);
}

/** Splits a single PDF line into column cells whenever a wide horizontal gap appears. */
export function splitLineIntoCells(line: PdfPageLine): string[] {
  if (line.spans.length === 0) return [];
  const gapThreshold = Math.max(14, line.fontSize * 1.4);
  const cells: string[] = [];
  let current = line.spans[0]!.str;
  let prevEnd = line.spans[0]!.x + line.spans[0]!.width;

  for (let i = 1; i < line.spans.length; i++) {
    const sp = line.spans[i]!;
    const gap = sp.x - prevEnd;
    if (gap >= gapThreshold) {
      cells.push(current.trim());
      current = sp.str;
    } else {
      current += (gap > 1.5 ? " " : "") + sp.str;
    }
    prevEnd = Math.max(prevEnd, sp.x + sp.width);
  }
  cells.push(current.trim());
  return cells.filter((c) => c.length > 0);
}

export interface DetectedBlock {
  kind: "heading" | "paragraph" | "table";
  text?: string;
  fontSize?: number;
  rows?: string[][];
}

export function detectTableRowsFromLines(lines: PdfPageLine[]): DetectedBlock[] {
  if (lines.length === 0) return [];

  const sortedSizes = lines.map((l) => l.fontSize).sort((a, b) => a - b);
  const bodySize = sortedSizes[Math.floor(sortedSizes.length / 2)] || 11;

  const blocks: DetectedBlock[] = [];
  let tableBuf: string[][] = [];

  const flushTable = () => {
    if (tableBuf.length === 0) return;
    if (tableBuf.length >= 2) {
      const colCount = Math.max(...tableBuf.map((r) => r.length));
      const normalized = tableBuf.map((r) => {
        const copy = [...r];
        while (copy.length < colCount) copy.push("");
        return copy;
      });
      blocks.push({ kind: "table", rows: normalized });
    } else {
      blocks.push({
        kind: "paragraph",
        text: tableBuf[0]!.join("    "),
        fontSize: bodySize,
      });
    }
    tableBuf = [];
  };

  for (const line of lines) {
    const cells = splitLineIntoCells(line);
    if (cells.length >= 2) {
      tableBuf.push(cells);
      continue;
    }
    flushTable();
    if (line.fontSize >= bodySize * 1.22 && line.text.length <= 160) {
      blocks.push({ kind: "heading", text: line.text, fontSize: line.fontSize });
    } else {
      blocks.push({ kind: "paragraph", text: line.text, fontSize: bodySize });
    }
  }
  flushTable();
  return blocks;
}

function countNonSpaceChars(lines: PdfPageLine[]): number {
  let count = 0;
  for (const l of lines) {
    count += l.text.replace(/\s+/g, "").length;
  }
  return count;
}

async function extractConvertedPages(
  pdfDoc: pdfjsLib.PDFDocumentProxy,
  options: PdfConvertOptions
): Promise<{ pages: ExtractedConvertedPage[]; stats: PdfConvertStats }> {
  const pageNums =
    options.pageNumbers && options.pageNumbers.length > 0
      ? options.pageNumbers
      : Array.from({ length: pdfDoc.numPages }, (_, i) => i + 1);

  const enableOcr = options.enableOcr !== false;
  const forceOcr = Boolean(options.forceOcr);
  const ocrLang: PdfOcrLang = options.ocrLang ?? "vie+eng";
  const ocrEngineChoice: PdfOcrEngineChoice = options.ocrEngine ?? "auto";
  const enablePostProcess = options.enablePostProcess !== false;
  const embedScanImageFallback = options.embedScanImageFallback !== false;

  const stats: PdfConvertStats = {
    totalPages: pageNums.length,
    digitalPages: 0,
    ocrPages: 0,
    imageFallbackPages: 0,
    emptyPages: 0,
  };

  const results: ExtractedConvertedPage[] = [];
  const sessions: {
    paddle: PaddleOcrSession | null;
    tesseract: OfflineOcrSession | null;
  } = { paddle: null, tesseract: null };
  let paddleFailed = false;

  const ensureOcrAndRun = async (
    rendered: { canvas: HTMLCanvasElement; widthPt: number; heightPt: number },
    pageNum: number,
    pageIndex: number
  ): Promise<PdfPageLine[]> => {
    const emit = (innerPct: number, statusVi: string) => {
      const overall = Math.round(
        ((pageIndex + innerPct / 100) / Math.max(1, pageNums.length)) * 100
      );
      options.onProgress?.({
        page: pageNum,
        total: pageNums.length,
        stage: `Trang ${pageNum}: ${statusVi}`,
        percent: overall,
      });
    };

    // Prefer PaddleOCR v5 Det + VieSVTR Vietnamese CTC Rec (ONNX) when allowed
    if ((ocrEngineChoice === "auto" || ocrEngineChoice === "paddle") && !paddleFailed) {
      try {
        if (!sessions.paddle) {
          const available = await isPaddleOcrAvailable();
          if (!available) throw new Error("PaddleOCR ONNX assets not found");
          sessions.paddle = await createPaddleOcrSession(emit);
        }
        const lines = await sessions.paddle.recognizeCanvas(
          rendered.canvas,
          rendered.widthPt,
          rendered.heightPt
        );
        stats.ocrEngineUsed = "paddle";
        return lines;
      } catch {
        paddleFailed = true;
      }
    }

    // Fallback (or explicit choice): offline Tesseract.js
    if (!sessions.tesseract) {
      emit(5, "Đang nạp bộ OCR dự phòng (Tesseract.js)...");
      sessions.tesseract = await createOfflineOcrSession(ocrLang, emit);
    }
    stats.ocrEngineUsed = "tesseract";
    return sessions.tesseract.recognizeCanvas(
      rendered.canvas,
      rendered.widthPt,
      rendered.heightPt
    );
  };

  try {
    for (let i = 0; i < pageNums.length; i++) {
      const pageNum = pageNums[i]!;
      const basePct = Math.round((i / Math.max(1, pageNums.length)) * 100);
      options.onProgress?.({
        page: pageNum,
        total: pageNums.length,
        stage: `Đang phân tích trang ${pageNum}...`,
        percent: basePct,
      });

      const page = await pdfDoc.getPage(pageNum);
      const baseVp = page.getViewport({ scale: 1 });
      const digitalLines = forceOcr
        ? []
        : await extractPdfPageLines(pdfDoc, pageNum);
      const digitalChars = countNonSpaceChars(digitalLines);

      if (!forceOcr && digitalChars >= 15) {
        stats.digitalPages += 1;
        results.push({
          pageNumber: pageNum,
          widthPt: baseVp.width,
          heightPt: baseVp.height,
          lines: digitalLines,
          source: "digital",
        });
        continue;
      }

      let ocrLines: PdfPageLine[] = [];
      let fallbackImage: ExtractedConvertedPage["fallbackImage"];

      if (enableOcr && options.ocrRunner) {
        options.onProgress?.({
          page: pageNum,
          total: pageNums.length,
          stage: `Đang OCR trang ${pageNum}...`,
          percent: basePct,
        });
        ocrLines = await options.ocrRunner(pageNum, baseVp.width, baseVp.height);
      } else if (enableOcr || embedScanImageFallback) {
        options.onProgress?.({
          page: pageNum,
          total: pageNums.length,
          stage: `Đang kết xuất ảnh trang ${pageNum}...`,
          percent: basePct,
        });
        const rendered = await renderPdfPageToCanvas(pdfDoc, pageNum);
        if (rendered) {
          if (embedScanImageFallback) {
            fallbackImage = {
              bytes: rendered.pngBytes,
              widthPx: rendered.widthPx,
              heightPx: rendered.heightPx,
            };
          }
          if (enableOcr) {
            ocrLines = await ensureOcrAndRun(rendered, pageNum, i);
          }
        }
      }

      if (ocrLines.length > 0 && enablePostProcess) {
        ocrLines = postProcessPageLines(ocrLines);
      }

      if (ocrLines.length > 0 && options.enableAiPolish) {
        const aiCfg = loadLocalAiConfig();
        if (aiCfg.enabled) {
          options.onProgress?.({
            page: pageNum,
            total: pageNums.length,
            stage: `Đang tinh chỉnh chính tả trang ${pageNum} bằng AI cục bộ...`,
            percent: Math.min(95, basePct + Math.round(50 / Math.max(1, pageNums.length))),
          });
          try {
            const joined = ocrLines.map((l) => l.text).join("\n");
            const polished = await polishVietnameseOcrWithLocalAi(joined, aiCfg);
            const polishedLines = polished.split(/\r?\n/).map((s) => s.trim());
            if (polishedLines.length === ocrLines.length) {
              ocrLines = ocrLines.map((l, idx) => ({
                ...l,
                text: polishedLines[idx] || l.text,
              }));
            }
          } catch {
            // Keep rule-polished OCR text if local LLM is offline
          }
        }
      }

      if (ocrLines.length > 0 && countNonSpaceChars(ocrLines) > 0) {
        stats.ocrPages += 1;
        results.push({
          pageNumber: pageNum,
          widthPt: baseVp.width,
          heightPt: baseVp.height,
          lines: ocrLines,
          source: "ocr",
        });
      } else if (digitalLines.length > 0) {
        stats.digitalPages += 1;
        results.push({
          pageNumber: pageNum,
          widthPt: baseVp.width,
          heightPt: baseVp.height,
          lines: digitalLines,
          source: "digital",
        });
      } else if (fallbackImage && embedScanImageFallback) {
        stats.imageFallbackPages += 1;
        results.push({
          pageNumber: pageNum,
          widthPt: baseVp.width,
          heightPt: baseVp.height,
          lines: [],
          fallbackImage,
          source: "image",
        });
      } else {
        stats.emptyPages += 1;
        results.push({
          pageNumber: pageNum,
          widthPt: baseVp.width,
          heightPt: baseVp.height,
          lines: [],
          source: "empty",
        });
      }
    }
  } finally {
    await Promise.allSettled([
      sessions.paddle ? sessions.paddle.terminate() : Promise.resolve(),
      sessions.tesseract ? sessions.tesseract.terminate() : Promise.resolve(),
    ]);
  }

  options.onProgress?.({
    page: pageNums[pageNums.length - 1] ?? 1,
    total: pageNums.length,
    stage: "Đang dựng cấu trúc Word (.docx)...",
    percent: 98,
  });

  return { pages: results, stats };
}

const NO_BORDER = {
  top: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  bottom: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  left: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  right: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
};

const THIN_BORDER = {
  top: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
  bottom: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
  left: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
  right: { style: BorderStyle.SINGLE, size: 4, color: "CBD5E1" },
};

function buildHeaderTwoColTable(
  leftLines: string[],
  rightLines: string[]
): Table {
  const makeCellParas = (lines: string[]) =>
    lines.map((line, idx) => {
      const isUpper =
        line.length >= 4 &&
        line === line.toUpperCase() &&
        line !== line.toLowerCase();
      const isMotto = /Độc\s+lập\s*[-–]\s*Tự\s+do\s*[-–]\s*Hạnh\s+phúc/i.test(line);
      const isDate = /\bngày\b.*\btháng\b|\bnăm\s+\d{4}/i.test(line);
      return new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: idx === lines.length - 1 ? 60 : 20 },
        children: [
          new TextRun({
            text: line,
            font: "Times New Roman",
            size: isDate ? 23 : 24,
            bold: isUpper || isMotto,
            italics: isDate,
          }),
        ],
      });
    });

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      ...NO_BORDER,
      insideHorizontal: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
      insideVertical: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
    },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: 40, type: WidthType.PERCENTAGE },
            borders: NO_BORDER,
            children: makeCellParas(leftLines),
          }),
          new TableCell({
            width: { size: 60, type: WidthType.PERCENTAGE },
            borders: NO_BORDER,
            children: makeCellParas(rightLines),
          }),
        ],
      }),
    ],
  });
}

function buildSignatureTwoColTable(
  leftLines: string[],
  rightLines: string[]
): Table {
  const leftParas = leftLines.map((line, idx) => {
    const isLabel = /^Nơi\s+nhận/i.test(line);
    return new Paragraph({
      alignment: AlignmentType.LEFT,
      spacing: { before: 0, after: idx === leftLines.length - 1 ? 20 : 12 },
      children: [
        new TextRun({
          text: line,
          font: "Times New Roman",
          size: isLabel ? 24 : 22,
          bold: isLabel,
          italics: isLabel,
        }),
      ],
    });
  });

  const rightParas: Paragraph[] = [];
  const hasSignerName = rightLines.length >= 2;
  rightLines.forEach((line, idx) => {
    const isLastSigner = hasSignerName && idx === rightLines.length - 1;
    if (isLastSigner) {
      // Leave clean blank vertical room for handwritten signature & red seal
      rightParas.push(new Paragraph({ spacing: { before: 420, after: 0 }, children: [] }));
    }
    const isUpper =
      line.length >= 3 &&
      line === line.toUpperCase() &&
      line !== line.toLowerCase();
    rightParas.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 0, after: 20 },
        children: [
          new TextRun({
            text: line,
            font: "Times New Roman",
            size: 25,
            bold: isUpper || isLastSigner,
          }),
        ],
      })
    );
  });

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    borders: {
      ...NO_BORDER,
      insideHorizontal: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
      insideVertical: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
    },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: 46, type: WidthType.PERCENTAGE },
            borders: NO_BORDER,
            children:
              leftParas.length > 0
                ? leftParas
                : [new Paragraph({ children: [] })],
          }),
          new TableCell({
            width: { size: 54, type: WidthType.PERCENTAGE },
            borders: NO_BORDER,
            children:
              rightParas.length > 0
                ? rightParas
                : [new Paragraph({ children: [] })],
          }),
        ],
      }),
    ],
  });
}

function structuredBlockToDocx(blk: StructuredDocBlock): Array<Paragraph | Table> {
  if (blk.kind === "header-two-col") {
    return [
      buildHeaderTwoColTable(blk.leftLines, blk.rightLines),
      new Paragraph({ spacing: { after: 120 }, children: [] }),
    ];
  }

  if (blk.kind === "signature-two-col") {
    return [
      new Paragraph({ spacing: { before: 160 }, children: [] }),
      buildSignatureTwoColTable(blk.leftLines, blk.rightLines),
    ];
  }

  if (blk.kind === "doc-title") {
    const out: Paragraph[] = [
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 120, after: blk.subtitle ? 40 : 120 },
        children: [
          new TextRun({
            text: blk.text,
            font: "Times New Roman",
            size: 28,
            bold: true,
          }),
        ],
      }),
    ];
    if (blk.subtitle) {
      out.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 0, after: 140 },
          children: [
            new TextRun({
              text: blk.subtitle,
              font: "Times New Roman",
              size: 26,
              bold: true,
            }),
          ],
        })
      );
    }
    return out;
  }

  if (blk.kind === "heading") {
    const heading =
      blk.level === 1
        ? HeadingLevel.HEADING_1
        : blk.level === 2
          ? HeadingLevel.HEADING_2
          : HeadingLevel.HEADING_3;
    return [
      new Paragraph({
        heading,
        spacing: {
          before: blk.level === 1 ? 180 : 120,
          after: 60,
        },
        children: [
          new TextRun({
            text: blk.text,
            font: "Times New Roman",
            size: blk.level === 1 ? 26 : 26,
            bold: true,
            italics: blk.level === 3,
          }),
        ],
      }),
    ];
  }

  if (blk.kind === "list-item") {
    const leftTwips = blk.level === 1 ? 1080 : 720;
    return [
      new Paragraph({
        alignment: AlignmentType.BOTH,
        indent: { left: leftTwips, hanging: 240 },
        spacing: { before: 0, after: 60, line: 288 },
        children: [
          new TextRun({
            text: `${blk.marker} `,
            font: "Times New Roman",
            size: 26,
            bold: blk.level === 1 && /\)$/.test(blk.marker),
          }),
          new TextRun({
            text: blk.text,
            font: "Times New Roman",
            size: 26,
          }),
        ],
      }),
    ];
  }

  if (blk.kind === "table") {
    const tbl = new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: blk.rows.map(
        (r, rIdx) =>
          new TableRow({
            tableHeader: rIdx === 0,
            children: r.map((cellText, cIdx) => {
              const wPct = blk.colWeightPcts[cIdx];
              return new TableCell({
                width: wPct ? { size: wPct, type: WidthType.PERCENTAGE } : undefined,
                borders: blk.borderless ? NO_BORDER : THIN_BORDER,
                shading:
                  !blk.borderless && rIdx === 0
                    ? { fill: "F1F5F9", type: ShadingType.CLEAR, color: "auto" }
                    : undefined,
                children: [
                  new Paragraph({
                    spacing: { before: 40, after: 40 },
                    children: [
                      new TextRun({
                        text: cellText,
                        bold: !blk.borderless && rIdx === 0,
                        font: "Times New Roman",
                        size: 24,
                      }),
                    ],
                  }),
                ],
              });
            }),
          })
      ),
    });
    return [tbl, new Paragraph({ spacing: { after: 80 }, children: [] })];
  }

  const alignment =
    blk.align === "center"
      ? AlignmentType.CENTER
      : blk.align === "right"
        ? AlignmentType.RIGHT
        : blk.align === "justify"
          ? AlignmentType.BOTH
          : AlignmentType.LEFT;

  return [
    new Paragraph({
      alignment,
      indent: blk.firstLineIndent ? { firstLine: 720 } : undefined,
      spacing: { before: 0, after: 80, line: 288 },
      children: [
        new TextRun({
          text: blk.text,
          font: "Times New Roman",
          size: 26,
        }),
      ],
    }),
  ];
}

export async function convertPdfToDocxDetailed(
  pdfDoc: pdfjsLib.PDFDocumentProxy,
  options: PdfConvertOptions = {}
): Promise<{ bytes: Uint8Array; stats: PdfConvertStats }> {
  const { pages, stats } = await extractConvertedPages(pdfDoc, options);
  const children: Array<Paragraph | Table> = [];

  for (let pIdx = 0; pIdx < pages.length; pIdx++) {
    const pg = pages[pIdx]!;

    if (pIdx > 0 && (pg.lines.length > 0 || pg.fallbackImage)) {
      children.push(new Paragraph({ pageBreakBefore: true, children: [] }));
    }

    if (pg.lines.length === 0 && pg.fallbackImage) {
      const targetW = 540;
      const ratio =
        pg.fallbackImage.widthPx > 0
          ? pg.fallbackImage.heightPx / pg.fallbackImage.widthPx
          : 1.414;
      const targetH = Math.min(760, Math.round(targetW * ratio));
      children.push(
        new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            new ImageRun({
              data: pg.fallbackImage.bytes,
              transformation: { width: targetW, height: targetH },
            }),
          ],
        })
      );
      continue;
    }

    const structured = analyzePageLayout(pg.lines, pg.widthPt, pg.heightPt, {
      isFirstPage: pIdx === 0,
      isLastPage: pIdx === pages.length - 1,
    });
    for (const blk of structured) {
      children.push(...structuredBlockToDocx(blk));
    }
  }

  if (children.length === 0) {
    children.push(
      new Paragraph({
        children: [
          new TextRun({
            text: "(Không tìm thấy văn bản hoặc không nhận diện được chữ trong các trang đã chọn.)",
          }),
        ],
      })
    );
  }

  const doc = new Document({
    sections: [{ children }],
  });
  const base64 = await Packer.toBase64String(doc);
  const bin = atob(base64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return { bytes, stats };
}

export async function convertPdfToDocxBytes(
  pdfDoc: pdfjsLib.PDFDocumentProxy,
  options: PdfConvertOptions = {}
): Promise<Uint8Array> {
  const { bytes } = await convertPdfToDocxDetailed(pdfDoc, options);
  return bytes;
}

export async function convertPdfToXlsxDetailed(
  pdfDoc: pdfjsLib.PDFDocumentProxy,
  options: PdfConvertOptions = {}
): Promise<{ bytes: Uint8Array; stats: PdfConvertStats }> {
  const XLSX = await import("xlsx");
  const { pages, stats } = await extractConvertedPages(pdfDoc, {
    ...options,
    embedScanImageFallback: false,
  });

  const wb = XLSX.utils.book_new();
  const mergedRows: string[][] = [];

  for (const pg of pages) {
    const pageRows = pg.lines.map((l) => {
      const cells = splitLineIntoCells(l);
      return cells.length > 0 ? cells : [l.text];
    });

    if (options.mergeSheets) {
      if (mergedRows.length > 0 && pageRows.length > 0) mergedRows.push([]);
      mergedRows.push(...pageRows);
    } else {
      const ws = XLSX.utils.aoa_to_sheet(pageRows.length > 0 ? pageRows : [[""]]);
      XLSX.utils.book_append_sheet(wb, ws, `Trang ${pg.pageNumber}`.slice(0, 31));
    }
  }

  if (options.mergeSheets) {
    const ws = XLSX.utils.aoa_to_sheet(mergedRows.length > 0 ? mergedRows : [[""]]);
    XLSX.utils.book_append_sheet(wb, ws, "Du lieu PDF");
  }

  const out = XLSX.write(wb, { bookType: "xlsx", type: "array" }) as ArrayBuffer;
  return { bytes: new Uint8Array(out), stats };
}

export async function convertPdfToXlsxBytes(
  pdfDoc: pdfjsLib.PDFDocumentProxy,
  options: PdfConvertOptions = {}
): Promise<Uint8Array> {
  const { bytes } = await convertPdfToXlsxDetailed(pdfDoc, options);
  return bytes;
}
