import { PDFDocument, StandardFonts, degrees } from "pdf-lib";
import type * as pdfjsLib from "pdfjs-dist";
import { diffText, type TextChunk } from "@/engines/docx-engine";
import {
  hexToRgbColor,
  renderVietnameseLabelPng,
} from "@/modules/pdf/features/pdfAnnotationsEngine";
import { extractPdfPageLines } from "@/modules/pdf/features/pdfConvertEngine";

/**
 * Phase 3C — Pro PDF Engine (100% offline):
 * Stamp / Watermark / Header-Footer, Bates Numbering, Crop, Metadata/Sanitize,
 * Embedded Attachments, PDF Text Comparison, and Measurement Scale Converter.
 */

const MM_TO_PT = 72 / 25.4;

export type PdfMeasureUnit = "mm" | "cm" | "m" | "in";

export function formatMeasuredDistance(
  dxPx: number,
  dyPx: number,
  pageWidthPx: number,
  pageWidthPt: number,
  scaleRatio: number,
  unit: PdfMeasureUnit
): string {
  const distPx = Math.hypot(dxPx, dyPx);
  const ptPerPx = pageWidthPx > 0 ? pageWidthPt / pageWidthPx : 1;
  const distPt = distPx * ptPerPx * Math.max(0.001, scaleRatio);
  const distMm = distPt / MM_TO_PT;
  if (unit === "cm") return `${(distMm / 10).toFixed(2)} cm`;
  if (unit === "m") return `${(distMm / 1000).toFixed(3)} m`;
  if (unit === "in") return `${(distPt / 72).toFixed(2)} in`;
  return `${distMm.toFixed(1)} mm`;
}

export async function applyStampWatermarkHf(
  bytes: Uint8Array,
  opts: {
    kind: "stamp" | "watermark" | "header" | "footer";
    text: string;
    color?: string;
    opacity?: number;
    pageNumbers?: number[];
    includePageNumber?: boolean;
  }
): Promise<Uint8Array> {
  const doc = await PDFDocument.load(bytes, { ignoreEncryption: true });
  const font = await doc.embedFont(StandardFonts.HelveticaBold);
  const total = doc.getPageCount();
  const targets =
    opts.pageNumbers && opts.pageNumbers.length > 0
      ? opts.pageNumbers
      : Array.from({ length: total }, (_, i) => i + 1);
  const color = hexToRgbColor(opts.color ?? (opts.kind === "stamp" ? "#DC2626" : "#475569"));
  const opacity = opts.opacity ?? (opts.kind === "watermark" ? 0.22 : 0.88);

  const labelImg = await renderVietnameseLabelPng(opts.text, {
    color: opts.color ?? (opts.kind === "stamp" ? "#DC2626" : "#475569"),
    fontSizePx: opts.kind === "watermark" ? 42 : opts.kind === "stamp" ? 26 : 11,
    bold: opts.kind === "stamp" || opts.kind === "watermark",
    borderColor: opts.kind === "stamp" ? opts.color ?? "#DC2626" : undefined,
    paddingX: opts.kind === "stamp" ? 18 : 8,
    paddingY: opts.kind === "stamp" ? 8 : 4,
  });
  const embedded = labelImg ? await doc.embedPng(labelImg.bytes) : null;

  for (const pNum of targets) {
    const page = doc.getPage(Math.min(total, Math.max(1, pNum)) - 1);
    const { width, height } = page.getSize();
    const textWithNum =
      opts.includePageNumber && (opts.kind === "header" || opts.kind === "footer")
        ? `${opts.text} (${pNum}/${total})`
        : opts.text;

    if (opts.kind === "watermark") {
      if (embedded && labelImg) {
        const w = Math.min(width * 0.72, labelImg.width * 1.4);
        const h = (labelImg.height / labelImg.width) * w;
        page.drawImage(embedded, {
          x: (width - w) / 2,
          y: (height - h) / 2 + w * 0.22,
          width: w,
          height: h,
          rotate: degrees(-35),
          opacity,
        });
      } else {
        const ascii = opts.text.replace(/[^\x20-\x7E]/g, "?");
        page.drawText(ascii, {
          x: width * 0.22,
          y: height * 0.55,
          size: 42,
          font,
          color,
          opacity,
          rotate: degrees(-35),
        });
      }
    } else if (opts.kind === "stamp") {
      if (embedded && labelImg) {
        const w = Math.min(200, labelImg.width);
        const h = (labelImg.height / labelImg.width) * w;
        page.drawImage(embedded, {
          x: width - w - 36,
          y: height - h - 42,
          width: w,
          height: h,
          rotate: degrees(-10),
          opacity,
        });
      } else {
        const ascii = opts.text.replace(/[^\x20-\x7E]/g, "?");
        page.drawText(ascii, {
          x: width - 170,
          y: height - 56,
          size: 20,
          font,
          color,
          opacity,
        });
      }
    } else {
      const y = opts.kind === "header" ? height - 28 : 16;
      if (embedded && labelImg && !opts.includePageNumber) {
        const h = Math.min(18, labelImg.height);
        const w = (labelImg.width / labelImg.height) * h;
        page.drawImage(embedded, { x: (width - w) / 2, y, width: w, height: h, opacity });
      } else {
        const ascii = textWithNum.replace(/[^\x20-\x7E]/g, "?");
        const tw = font.widthOfTextAtSize(ascii, 9);
        page.drawText(ascii, {
          x: Math.max(20, (width - tw) / 2),
          y,
          size: 9,
          font,
          color,
          opacity,
        });
      }
    }
  }

  return doc.save();
}

export async function applyBatesNumbering(
  bytes: Uint8Array,
  opts: {
    prefix: string;
    startNumber: number;
    digits: number;
    suffix: string;
    corner: "top-left" | "top-right" | "bottom-left" | "bottom-right";
    pageNumbers?: number[];
  }
): Promise<Uint8Array> {
  const doc = await PDFDocument.load(bytes, { ignoreEncryption: true });
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const total = doc.getPageCount();
  const targets =
    opts.pageNumbers && opts.pageNumbers.length > 0
      ? opts.pageNumbers
      : Array.from({ length: total }, (_, i) => i + 1);

  targets.forEach((pNum, idx) => {
    const page = doc.getPage(Math.min(total, Math.max(1, pNum)) - 1);
    const { width, height } = page.getSize();
    const numStr = String(opts.startNumber + idx).padStart(Math.max(1, opts.digits), "0");
    const label = `${opts.prefix}${numStr}${opts.suffix}`.replace(/[^\x20-\x7E]/g, "");
    const size = 9;
    const tw = font.widthOfTextAtSize(label, size);
    const x = opts.corner.includes("right") ? Math.max(16, width - tw - 24) : 24;
    const y = opts.corner.includes("top") ? height - 24 : 16;
    page.drawText(label, { x, y, size, font, color: hexToRgbColor("#1E293B") });
  });

  return doc.save();
}

export async function cropPdfPages(
  bytes: Uint8Array,
  opts: {
    topMm: number;
    bottomMm: number;
    leftMm: number;
    rightMm: number;
    pageNumbers?: number[];
  }
): Promise<Uint8Array> {
  const doc = await PDFDocument.load(bytes, { ignoreEncryption: true });
  const total = doc.getPageCount();
  const targets =
    opts.pageNumbers && opts.pageNumbers.length > 0
      ? opts.pageNumbers
      : Array.from({ length: total }, (_, i) => i + 1);

  for (const pNum of targets) {
    const page = doc.getPage(Math.min(total, Math.max(1, pNum)) - 1);
    const { x, y, width, height } = page.getMediaBox();
    const left = Math.max(0, opts.leftMm * MM_TO_PT);
    const right = Math.max(0, opts.rightMm * MM_TO_PT);
    const top = Math.max(0, opts.topMm * MM_TO_PT);
    const bottom = Math.max(0, opts.bottomMm * MM_TO_PT);
    const nextW = Math.max(36, width - left - right);
    const nextH = Math.max(36, height - top - bottom);
    page.setCropBox(x + left, y + bottom, nextW, nextH);
  }

  return doc.save();
}

export interface PdfMetadataInfo {
  title: string;
  author: string;
  subject: string;
  keywords: string;
  creator: string;
  producer: string;
  pageCount: number;
}

export async function readPdfMetadata(bytes: Uint8Array): Promise<PdfMetadataInfo> {
  const doc = await PDFDocument.load(bytes, { ignoreEncryption: true });
  return {
    title: doc.getTitle() ?? "",
    author: doc.getAuthor() ?? "",
    subject: doc.getSubject() ?? "",
    keywords: doc.getKeywords() ?? "",
    creator: doc.getCreator() ?? "",
    producer: doc.getProducer() ?? "",
    pageCount: doc.getPageCount(),
  };
}

export async function updatePdfMetadata(
  bytes: Uint8Array,
  meta: Partial<PdfMetadataInfo>,
  sanitize = false
): Promise<Uint8Array> {
  const doc = await PDFDocument.load(bytes, { ignoreEncryption: true });
  if (sanitize) {
    doc.setTitle("");
    doc.setAuthor("");
    doc.setSubject("");
    doc.setKeywords([]);
    doc.setCreator("VN-Office");
    doc.setProducer("VN-Office");
  } else {
    if (meta.title !== undefined) doc.setTitle(meta.title);
    if (meta.author !== undefined) doc.setAuthor(meta.author);
    if (meta.subject !== undefined) doc.setSubject(meta.subject);
    if (meta.keywords !== undefined) {
      doc.setKeywords(
        meta.keywords
          .split(/[,;]+/)
          .map((s) => s.trim())
          .filter(Boolean)
      );
    }
    if (meta.creator !== undefined) doc.setCreator(meta.creator);
  }
  return doc.save();
}

export async function attachFileToPdf(
  bytes: Uint8Array,
  file: { name: string; bytes: Uint8Array; mimeType?: string; description?: string }
): Promise<Uint8Array> {
  const doc = await PDFDocument.load(bytes, { ignoreEncryption: true });
  await doc.attach(file.bytes, file.name, {
    mimeType: file.mimeType || "application/octet-stream",
    description: file.description || "Đính kèm bởi VN-Office",
    creationDate: new Date(),
    modificationDate: new Date(),
  });
  return doc.save();
}

export interface PdfPageDiffResult {
  pageNumber: number;
  leftText: string;
  rightText: string;
  chunks: TextChunk[];
  hasChanges: boolean;
}

export async function compareTwoPdfsText(
  docA: pdfjsLib.PDFDocumentProxy,
  docB: pdfjsLib.PDFDocumentProxy
): Promise<PdfPageDiffResult[]> {
  const maxPages = Math.max(docA.numPages, docB.numPages);
  const results: PdfPageDiffResult[] = [];
  for (let p = 1; p <= maxPages; p++) {
    const leftText =
      p <= docA.numPages
        ? (await extractPdfPageLines(docA, p)).map((l) => l.text).join("\n")
        : "";
    const rightText =
      p <= docB.numPages
        ? (await extractPdfPageLines(docB, p)).map((l) => l.text).join("\n")
        : "";
    const chunks = diffText(leftText, rightText, "word");
    const hasChanges = chunks.some((c) => c.kind !== "keep");
    results.push({ pageNumber: p, leftText, rightText, chunks, hasChanges });
  }
  return results;
}
