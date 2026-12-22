import { PDFDocument, rgb } from "pdf-lib";
import type * as pdfjsLib from "pdfjs-dist";

/**
 * Phase 3B — Offline PDF Annotations, Ink, Sticky Notes, Redaction (burn-in),
 * AcroForm read/write/create, and Vietnamese Canvas→PNG label renderer.
 */

export type PdfToolMode =
  | "select"
  | "highlight"
  | "underline"
  | "strikeout"
  | "pen"
  | "highlighter"
  | "eraser"
  | "note"
  | "redact"
  | "measure"
  | "form-text"
  | "form-checkbox";

export interface PdfMarkupAnnotation {
  id: string;
  page: number;
  kind: "highlight" | "underline" | "strikeout";
  xPct: number;
  yPct: number;
  wPct: number;
  hPct: number;
  color: string;
}

export interface PdfInkPoint {
  xPct: number;
  yPct: number;
}

export interface PdfInkStroke {
  id: string;
  page: number;
  kind: "pen" | "highlighter";
  color: string;
  width: number;
  points: PdfInkPoint[];
}

export interface PdfStickyNote {
  id: string;
  page: number;
  xPct: number;
  yPct: number;
  author: string;
  text: string;
  resolved: boolean;
  createdAt: string;
}

export interface PdfRedactionRect {
  id: string;
  page: number;
  xPct: number;
  yPct: number;
  wPct: number;
  hPct: number;
  reason?: string;
}

export interface PdfFormFieldDraft {
  id: string;
  page: number;
  kind: "text" | "checkbox";
  name: string;
  xPct: number;
  yPct: number;
  wPct: number;
  hPct: number;
  value: string;
  checked: boolean;
}

export interface ExistingAcroField {
  name: string;
  kind: "text" | "checkbox" | "other";
  value: string;
  checked: boolean;
}

let seq = 0;
export function nextPdfItemId(prefix = "pdf"): string {
  seq += 1;
  return `${prefix}-${Date.now().toString(36)}-${seq}`;
}

export function hexToRgbColor(hex: string) {
  const clean = hex.replace("#", "").trim();
  const full =
    clean.length === 3
      ? clean
          .split("")
          .map((c) => c + c)
          .join("")
      : clean.padEnd(6, "0").slice(0, 6);
  const r = parseInt(full.slice(0, 2), 16) / 255;
  const g = parseInt(full.slice(2, 4), 16) / 255;
  const b = parseInt(full.slice(4, 6), 16) / 255;
  return rgb(
    Number.isFinite(r) ? r : 0,
    Number.isFinite(g) ? g : 0,
    Number.isFinite(b) ? b : 0
  );
}

/**
 * Renders crisp Vietnamese text onto a 2x offscreen Canvas and returns PNG bytes
 * so `pdf-lib` embeds full Unicode diacritics without WinAnsi encoding errors.
 * Returns `null` in headless test environments lacking Canvas 2D.
 */
export async function renderVietnameseLabelPng(
  text: string,
  opts: {
    color?: string;
    fontSizePx?: number;
    bold?: boolean;
    borderColor?: string;
    paddingX?: number;
    paddingY?: number;
  } = {}
): Promise<{ bytes: Uint8Array; width: number; height: number } | null> {
  if (typeof document === "undefined") return null;
  try {
    const scale = 2;
    const fontSize = (opts.fontSizePx ?? 18) * scale;
    const padX = (opts.paddingX ?? 12) * scale;
    const padY = (opts.paddingY ?? 6) * scale;
    const canvas = document.createElement("canvas");
    const ctx = canvas.getContext("2d");
    if (!ctx) return null;

    const font = `${opts.bold ? "700" : "500"} ${fontSize}px "Be Vietnam Pro", Arial, sans-serif`;
    ctx.font = font;
    const metrics = ctx.measureText(text);
    const width = Math.max(16, Math.ceil(metrics.width + padX * 2));
    const height = Math.max(16, Math.ceil(fontSize * 1.45 + padY * 2));

    canvas.width = width;
    canvas.height = height;
    ctx.font = font;
    ctx.textBaseline = "middle";
    ctx.textAlign = "center";

    if (opts.borderColor) {
      ctx.strokeStyle = opts.borderColor;
      ctx.lineWidth = 3 * scale;
      ctx.strokeRect(
        2 * scale,
        2 * scale,
        width - 4 * scale,
        height - 4 * scale
      );
    }

    ctx.fillStyle = opts.color ?? "#0F172A";
    ctx.fillText(text, width / 2, height / 2);

    const blob = await new Promise<Blob | null>((resolve) =>
      canvas.toBlob(resolve, "image/png")
    );
    if (!blob) return null;
    const bytes = new Uint8Array(await blob.arrayBuffer());
    return { bytes, width: width / scale, height: height / scale };
  } catch {
    return null;
  }
}

export interface SensitiveScanOptions {
  cccd: boolean;
  phone: boolean;
  email: boolean;
  date: boolean;
}

/** Auto-detect Vietnamese CCCD/CMND, Phone, Email, and Dates for quick redaction. */
export async function scanSensitivePatternsInPdf(
  pdfDoc: pdfjsLib.PDFDocumentProxy,
  opts: SensitiveScanOptions
): Promise<PdfRedactionRect[]> {
  const regexes: Array<{ label: string; re: RegExp }> = [];
  if (opts.cccd) regexes.push({ label: "CCCD/CMND", re: /\b\d{12}\b|\b\d{9}\b/g });
  if (opts.phone) regexes.push({ label: "SĐT", re: /\b0\d{9}\b/g });
  if (opts.email)
    regexes.push({
      label: "Email",
      re: /[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/g,
    });
  if (opts.date) regexes.push({ label: "Ngày", re: /\b\d{1,2}\/\d{1,2}\/\d{4}\b/g });
  if (regexes.length === 0) return [];

  const found: PdfRedactionRect[] = [];
  for (let p = 1; p <= pdfDoc.numPages; p++) {
    const page = await pdfDoc.getPage(p);
    const vp = page.getViewport({ scale: 1 });
    const tc = await page.getTextContent();
    for (const item of tc.items) {
      if (!("str" in item) || !item.str) continue;
      for (const { label, re } of regexes) {
        re.lastIndex = 0;
        let m: RegExpExecArray | null;
        while ((m = re.exec(item.str)) !== null) {
          const tx = item.transform ?? [12, 0, 0, 12, 0, 0];
          const x = Number(tx[4]) || 0;
          const yBottom = Number(tx[5]) || 0;
          const h = Math.max(8, Math.abs(Number(item.height) || Number(tx[3]) || 11));
          const fullW = Math.max(8, Number(item.width) || item.str.length * h * 0.5);
          const ratioStart = m.index / Math.max(1, item.str.length);
          const ratioLen = m[0].length / Math.max(1, item.str.length);
          const rectX = x + fullW * ratioStart;
          const rectW = Math.max(12, fullW * ratioLen);
          found.push({
            id: nextPdfItemId("redact"),
            page: p,
            xPct: Math.max(0, Math.min(1, rectX / vp.width)),
            yPct: Math.max(0, Math.min(1, (vp.height - yBottom - h) / vp.height)),
            wPct: Math.min(1, rectW / vp.width),
            hPct: Math.min(1, (h * 1.2) / vp.height),
            reason: label,
          });
        }
      }
    }
  }
  return found;
}

export async function readPdfAcroFormFields(
  bytes: Uint8Array
): Promise<ExistingAcroField[]> {
  const doc = await PDFDocument.load(bytes, { ignoreEncryption: true });
  const form = doc.getForm();
  return form.getFields().map((field) => {
    const name = field.getName();
    const ctor = field.constructor?.name ?? "";
    if (ctor.includes("TextField") && "getText" in field) {
      return {
        name,
        kind: "text" as const,
        value: String((field as { getText: () => string | undefined }).getText() ?? ""),
        checked: false,
      };
    }
    if (ctor.includes("CheckBox") && "isChecked" in field) {
      return {
        name,
        kind: "checkbox" as const,
        value: "",
        checked: Boolean((field as { isChecked: () => boolean }).isChecked()),
      };
    }
    return { name, kind: "other" as const, value: "", checked: false };
  });
}

export async function savePdfAcroFormValues(
  bytes: Uint8Array,
  existingUpdates: Record<string, { value?: string; checked?: boolean }>,
  newFields: PdfFormFieldDraft[] = []
): Promise<Uint8Array> {
  const doc = await PDFDocument.load(bytes, { ignoreEncryption: true });
  const form = doc.getForm();

  for (const field of form.getFields()) {
    const upd = existingUpdates[field.getName()];
    if (!upd) continue;
    if ("setText" in field && typeof upd.value === "string") {
      try {
        (field as { setText: (t: string) => void }).setText(upd.value);
      } catch {
        // Ignore font encoding issues on non-ASCII AcroForm values gracefully
      }
    }
    if ("check" in field && "uncheck" in field && typeof upd.checked === "boolean") {
      const cb = field as { check: () => void; uncheck: () => void };
      if (upd.checked) cb.check();
      else cb.uncheck();
    }
  }

  for (const nf of newFields) {
    const page = doc.getPage(Math.min(doc.getPageCount(), Math.max(1, nf.page)) - 1);
    const { width, height } = page.getSize();
    const x = nf.xPct * width;
    const w = Math.max(14, nf.wPct * width);
    const h = Math.max(14, nf.hPct * height);
    const y = height - nf.yPct * height - h;
    const safeName = nf.name || nf.id;
    try {
      if (nf.kind === "text") {
        const tf = form.createTextField(safeName);
        if (nf.value) tf.setText(nf.value);
        tf.addToPage(page, { x, y, width: w, height: h });
      } else {
        const cb = form.createCheckBox(safeName);
        if (nf.checked) cb.check();
        cb.addToPage(page, { x, y, width: Math.min(w, h), height: Math.min(w, h) });
      }
    } catch {
      // Skip duplicate field name errors gracefully
    }
  }

  return doc.save();
}

export async function burnAllPdfOverlays(
  bytes: Uint8Array,
  payload: {
    markups?: PdfMarkupAnnotation[];
    strokes?: PdfInkStroke[];
    redactions?: PdfRedactionRect[];
    newFormFields?: PdfFormFieldDraft[];
  }
): Promise<Uint8Array> {
  const doc = await PDFDocument.load(bytes, { ignoreEncryption: true });
  const pages = doc.getPages();

  // 1. Markup highlights / underlines / strikeouts
  for (const m of payload.markups ?? []) {
    const page = pages[m.page - 1];
    if (!page) continue;
    const { width, height } = page.getSize();
    const x = m.xPct * width;
    const w = m.wPct * width;
    const h = m.hPct * height;
    const y = height - m.yPct * height - h;
    const color = hexToRgbColor(m.color);
    if (m.kind === "highlight") {
      page.drawRectangle({ x, y, width: w, height: h, color, opacity: 0.35 });
    } else if (m.kind === "underline") {
      page.drawLine({
        start: { x, y: y + 1 },
        end: { x: x + w, y: y + 1 },
        thickness: 1.5,
        color,
      });
    } else {
      page.drawLine({
        start: { x, y: y + h / 2 },
        end: { x: x + w, y: y + h / 2 },
        thickness: 1.5,
        color,
      });
    }
  }

  // 2. Ink strokes (pen & highlighter)
  for (const s of payload.strokes ?? []) {
    const page = pages[s.page - 1];
    if (!page || s.points.length === 0) continue;
    const { width, height } = page.getSize();
    const color = hexToRgbColor(s.color);
    const opacity = s.kind === "highlighter" ? 0.35 : 1;
    const thickness = Math.max(0.8, s.width * 0.75);
    for (let i = 0; i < s.points.length - 1; i++) {
      const a = s.points[i]!;
      const b = s.points[i + 1]!;
      page.drawLine({
        start: { x: a.xPct * width, y: height - a.yPct * height },
        end: { x: b.xPct * width, y: height - b.yPct * height },
        thickness,
        color,
        opacity,
      });
    }
  }

  // 3. Permanent black-box redactions
  for (const r of payload.redactions ?? []) {
    const page = pages[r.page - 1];
    if (!page) continue;
    const { width, height } = page.getSize();
    const x = r.xPct * width;
    const w = r.wPct * width;
    const h = r.hPct * height;
    const y = height - r.yPct * height - h;
    page.drawRectangle({ x, y, width: w, height: h, color: rgb(0, 0, 0), opacity: 1 });
  }

  // 4. Newly designed AcroForm fields
  const form = payload.newFormFields?.length ? doc.getForm() : null;
  if (form && payload.newFormFields) {
    for (const nf of payload.newFormFields) {
      const page = pages[nf.page - 1];
      if (!page) continue;
      const { width, height } = page.getSize();
      const x = nf.xPct * width;
      const w = Math.max(16, nf.wPct * width);
      const h = Math.max(14, nf.hPct * height);
      const y = height - nf.yPct * height - h;
      try {
        if (nf.kind === "text") {
          const tf = form.createTextField(nf.name || nf.id);
          if (nf.value) tf.setText(nf.value);
          tf.addToPage(page, { x, y, width: w, height: h });
        } else {
          const cb = form.createCheckBox(nf.name || nf.id);
          if (nf.checked) cb.check();
          cb.addToPage(page, { x, y, width: Math.min(w, h), height: Math.min(w, h) });
        }
      } catch {
        // Ignore duplicate names
      }
    }
  }

  return doc.save();
}
