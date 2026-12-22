import type * as pdfjsLib from "pdfjs-dist";
import type { PdfPageLine, PdfTextSpan } from "@/modules/pdf/features/pdfConvertEngine";

/**
 * 100% offline Vietnamese/English OCR engine powered by locally bundled
 * Tesseract.js worker + LSTM WASM cores + tessdata models in `public/ocr/`.
 * ZERO CDN requests, lazy-loaded only when a scanned PDF page needs OCR.
 */

export type PdfOcrLang = "vie+eng" | "vie" | "eng";

export interface OcrWordBox {
  text: string;
  x0: number;
  y0: number;
  x1: number;
  y1: number;
}

export interface OcrLineResult {
  text: string;
  x0: number;
  y0: number;
  x1: number;
  y1: number;
  words: OcrWordBox[];
}

export interface RenderedPdfPage {
  canvas: HTMLCanvasElement;
  pngBytes: Uint8Array;
  widthPx: number;
  heightPx: number;
  widthPt: number;
  heightPt: number;
}

export interface OfflineOcrSession {
  recognizeCanvas: (
    canvas: HTMLCanvasElement,
    pageWidthPt: number,
    pageHeightPt: number
  ) => Promise<PdfPageLine[]>;
  terminate: () => Promise<void>;
}

/**
 * Renders a PDF page onto an opaque white offscreen canvas for OCR and
 * optional image-fallback embedding into DOCX. Returns `null` in headless envs.
 */
export async function renderPdfPageToCanvas(
  pdfDoc: pdfjsLib.PDFDocumentProxy,
  pageNumber: number,
  maxDimPx = 2200
): Promise<RenderedPdfPage | null> {
  if (typeof document === "undefined") return null;

  const page = await pdfDoc.getPage(pageNumber);
  const baseViewport = page.getViewport({ scale: 1 });
  const maxSide = Math.max(baseViewport.width, baseViewport.height, 1);
  const scale = Math.min(2.2, Math.max(1.2, maxDimPx / maxSide));
  const viewport = page.getViewport({ scale });

  const canvas = document.createElement("canvas");
  canvas.width = Math.max(1, Math.ceil(viewport.width));
  canvas.height = Math.max(1, Math.ceil(viewport.height));

  const ctx = canvas.getContext("2d");
  if (!ctx) return null;

  // Transparent PDF pages turn black without an explicit white backdrop
  ctx.fillStyle = "#FFFFFF";
  ctx.fillRect(0, 0, canvas.width, canvas.height);

  await page.render({ canvasContext: ctx, viewport }).promise;

  const blob = await new Promise<Blob | null>((resolve) =>
    canvas.toBlob(resolve, "image/png")
  );
  if (!blob) return null;
  const pngBytes = new Uint8Array(await blob.arrayBuffer());

  return {
    canvas,
    pngBytes,
    widthPx: canvas.width,
    heightPx: canvas.height,
    widthPt: baseViewport.width,
    heightPt: baseViewport.height,
  };
}

/**
 * Extracts normalized line & word boxes from Tesseract.js output.
 * Handles v6 hierarchical `blocks -> paragraphs -> lines -> words`,
 * legacy flat `lines`, and plain `text` fallback cleanly.
 */
export function extractOcrLinesFromTesseractData(data: unknown): OcrLineResult[] {
  if (!data || typeof data !== "object") return [];
  const d = data as {
    blocks?: Array<{
      paragraphs?: Array<{
        lines?: Array<{
          text?: string;
          bbox?: { x0: number; y0: number; x1: number; y1: number };
          words?: Array<{
            text?: string;
            bbox?: { x0: number; y0: number; x1: number; y1: number };
          }>;
        }>;
      }>;
    }> | null;
    lines?: Array<{
      text?: string;
      bbox?: { x0: number; y0: number; x1: number; y1: number };
      words?: Array<{
        text?: string;
        bbox?: { x0: number; y0: number; x1: number; y1: number };
      }>;
    }> | null;
    text?: string;
  };

  const results: OcrLineResult[] = [];

  const pushRawLine = (line: {
    text?: string;
    bbox?: { x0: number; y0: number; x1: number; y1: number };
    words?: Array<{
      text?: string;
      bbox?: { x0: number; y0: number; x1: number; y1: number };
    }>;
  }) => {
    const cleanText = (line.text ?? "").replace(/\s+/g, " ").trim();
    if (!cleanText) return;
    const bbox = line.bbox ?? { x0: 0, y0: 0, x1: 100, y1: 14 };
    const words: OcrWordBox[] = [];
    for (const w of line.words ?? []) {
      const wt = (w.text ?? "").trim();
      if (!wt || !w.bbox) continue;
      words.push({
        text: wt,
        x0: w.bbox.x0,
        y0: w.bbox.y0,
        x1: w.bbox.x1,
        y1: w.bbox.y1,
      });
    }
    results.push({
      text: cleanText,
      x0: bbox.x0,
      y0: bbox.y0,
      x1: bbox.x1,
      y1: bbox.y1,
      words,
    });
  };

  if (Array.isArray(d.blocks) && d.blocks.length > 0) {
    for (const block of d.blocks) {
      for (const para of block.paragraphs ?? []) {
        for (const line of para.lines ?? []) {
          pushRawLine(line);
        }
      }
    }
  } else if (Array.isArray(d.lines) && d.lines.length > 0) {
    for (const line of d.lines) {
      pushRawLine(line);
    }
  }

  if (results.length === 0 && typeof d.text === "string" && d.text.trim()) {
    const textLines = d.text
      .split(/\r?\n/)
      .map((l) => l.trim())
      .filter(Boolean);
    textLines.forEach((text, idx) => {
      const y0 = 40 + idx * 24;
      results.push({
        text,
        x0: 40,
        y0,
        x1: 40 + Math.max(80, text.length * 9),
        y1: y0 + 18,
        words: [],
      });
    });
  }

  return results;
}

/**
 * Maps pixel-space OCR lines (origin top-left, Y down) into PDF point-space
 * `PdfPageLine[]` (origin bottom-left, Y up), keeping per-word spans so wide
 * horizontal gaps continue to be recognized as table columns.
 */
export function ocrLinesToPdfPageLines(
  ocrLines: OcrLineResult[],
  imageWidthPx: number,
  imageHeightPx: number,
  pageWidthPt: number,
  pageHeightPt: number
): PdfPageLine[] {
  if (ocrLines.length === 0 || imageWidthPx <= 0 || imageHeightPx <= 0) {
    return [];
  }

  const sx = pageWidthPt / imageWidthPx;
  const sy = pageHeightPt / imageHeightPx;

  const lines: PdfPageLine[] = [];
  for (const line of ocrLines) {
    const cleanText = line.text.replace(/\s+/g, " ").trim();
    if (!cleanText) continue;

    const lineHeightPt = Math.max(6, (line.y1 - line.y0) * sy);
    const fontSize = Math.max(7, Math.min(36, lineHeightPt * 0.78));
    const yPdf = Math.max(0, pageHeightPt - line.y1 * sy);

    let spans: PdfTextSpan[];
    if (line.words.length > 0) {
      spans = line.words
        .map((w) => ({
          str: w.text,
          x: Math.max(0, w.x0 * sx),
          y: Math.max(0, pageHeightPt - w.y1 * sy),
          width: Math.max(2, (w.x1 - w.x0) * sx),
          height: Math.max(6, (w.y1 - w.y0) * sy),
        }))
        .sort((a, b) => a.x - b.x);
    } else {
      spans = [
        {
          str: cleanText,
          x: Math.max(0, line.x0 * sx),
          y: yPdf,
          width: Math.max(6, (line.x1 - line.x0) * sx),
          height: lineHeightPt,
        },
      ];
    }

    lines.push({
      y: yPdf,
      fontSize,
      spans,
      text: cleanText,
    });
  }

  // Top-to-bottom ordering matching digital extraction (PDF Y grows upward)
  lines.sort((a, b) => b.y - a.y);
  return lines;
}

const OCR_STATUS_VI: Record<string, string> = {
  "loading tesseract core": "Đang nạp lõi OCR offline...",
  "initializing tesseract": "Đang khởi tạo bộ nhận diện...",
  "loading language traineddata": "Đang nạp mô hình tiếng Việt...",
  "initializing api": "Đang chuẩn bị nhận diện...",
  "recognizing text": "Đang nhận diện chữ từ ảnh...",
};

export async function createOfflineOcrSession(
  lang: PdfOcrLang = "vie+eng",
  onProgress?: (pct: number, statusVi: string) => void
): Promise<OfflineOcrSession> {
  const Tesseract = await import("tesseract.js");
  const baseHref = window.location.href;
  const workerPath = new URL("/ocr/worker.min.js", baseHref).href;
  const corePath = new URL("/ocr/core", baseHref).href;
  const langPath = new URL("/ocr/lang", baseHref).href;

  const worker = await Tesseract.createWorker(
    lang,
    Tesseract.OEM.LSTM_ONLY,
    {
      workerPath,
      corePath,
      langPath,
      workerBlobURL: false,
      cacheMethod: "none",
      gzip: true,
      legacyCore: false,
      legacyLang: false,
      logger: (msg) => {
        if (!onProgress) return;
        const pct = Math.max(0, Math.min(100, Math.round((msg.progress || 0) * 100)));
        const label = OCR_STATUS_VI[msg.status] ?? "Đang xử lý OCR offline...";
        onProgress(pct, label);
      },
    }
  );

  return {
    async recognizeCanvas(canvas, pageWidthPt, pageHeightPt) {
      const result = await worker.recognize(
        canvas,
        {},
        { blocks: true, text: true }
      );
      const ocrLines = extractOcrLinesFromTesseractData(result.data);
      return ocrLinesToPdfPageLines(
        ocrLines,
        canvas.width,
        canvas.height,
        pageWidthPt,
        pageHeightPt
      );
    },
    async terminate() {
      await worker.terminate();
    },
  };
}
