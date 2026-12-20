import { PDFDocument, degrees } from "pdf-lib";

export interface PageRangeResult {
  pages: number[];
  error?: string;
}

export interface SignaturePlacementOptions {
  pageNumberOneBased: number;
  imageBytes: Uint8Array;
  mimeType: "image/png" | "image/jpeg";
  /** Normalized 0..1 relative to the visually rendered page (top-left origin). */
  xPct: number;
  yPct: number;
  widthPct: number;
  heightPct: number;
  opacity?: number;
}

/**
 * Parses a Vietnamese/standard 1-based page range string such as "1-3, 5, 7-9".
 * Preserves user order and removes duplicates.
 */
export function parsePageRanges(
  expression: string,
  totalPages: number
): PageRangeResult {
  const trimmed = expression.trim();
  if (!trimmed) {
    return { pages: [], error: "Vui lòng nhập khoảng trang (ví dụ: 1-3, 5)." };
  }
  if (!Number.isInteger(totalPages) || totalPages < 1) {
    return { pages: [], error: "Tài liệu không có trang hợp lệ." };
  }

  const tokens = trimmed
    .split(/[,;]+/)
    .map((t) => t.trim())
    .filter(Boolean);

  if (tokens.length === 0) {
    return { pages: [], error: "Vui lòng nhập khoảng trang hợp lệ." };
  }

  const seen = new Set<number>();
  const pages: number[] = [];

  for (const token of tokens) {
    if (token.includes("-")) {
      const parts = token.split("-").map((p) => p.trim());
      if (parts.length !== 2 || !/^\d+$/.test(parts[0]) || !/^\d+$/.test(parts[1])) {
        return {
          pages: [],
          error: `Khoảng trang "${token}" không hợp lệ. Ví dụ đúng: 1-3.`,
        };
      }
      const start = Number(parts[0]);
      const end = Number(parts[1]);
      if (start < 1 || end < 1) {
        return {
          pages: [],
          error: `Số trang trong "${token}" phải lớn hơn hoặc bằng 1.`,
        };
      }
      if (start > end) {
        return {
          pages: [],
          error: `Khoảng trang "${token}" bị ngược (trang bắt đầu lớn hơn trang kết thúc).`,
        };
      }
      if (end > totalPages) {
        return {
          pages: [],
          error: `Trang ${end} vượt quá tổng số trang (${totalPages}).`,
        };
      }
      for (let p = start; p <= end; p++) {
        if (!seen.has(p)) {
          seen.add(p);
          pages.push(p);
        }
      }
    } else {
      if (!/^\d+$/.test(token)) {
        return {
          pages: [],
          error: `Giá trị "${token}" không phải số trang hợp lệ.`,
        };
      }
      const p = Number(token);
      if (p < 1 || p > totalPages) {
        return {
          pages: [],
          error: `Trang ${p} nằm ngoài phạm vi tài liệu (1–${totalPages}).`,
        };
      }
      if (!seen.has(p)) {
        seen.add(p);
        pages.push(p);
      }
    }
  }

  return { pages };
}

async function loadPdfDoc(bytes: Uint8Array): Promise<PDFDocument> {
  try {
    return await PDFDocument.load(bytes, { ignoreEncryption: true });
  } catch {
    throw new Error(
      "Không thể đọc cấu trúc tệp PDF. Tệp có thể bị hỏng hoặc được mã hóa bằng mật khẩu."
    );
  }
}

export async function getPdfPageCount(bytes: Uint8Array): Promise<number> {
  const doc = await loadPdfDoc(bytes);
  return doc.getPageCount();
}

export async function mergePdfBuffers(
  buffers: Uint8Array[]
): Promise<Uint8Array> {
  if (buffers.length < 2) {
    throw new Error("Cần ít nhất 2 tệp PDF để thực hiện gộp.");
  }

  const merged = await PDFDocument.create();
  for (let i = 0; i < buffers.length; i++) {
    const src = await loadPdfDoc(buffers[i]);
    const indices = src.getPageIndices();
    const copied = await merged.copyPages(src, indices);
    for (const page of copied) {
      merged.addPage(page);
    }
  }

  return merged.save();
}

export async function splitPdfBuffer(
  bytes: Uint8Array,
  pageNumbersOneBased: number[]
): Promise<Uint8Array> {
  if (pageNumbersOneBased.length === 0) {
    throw new Error("Chưa chọn trang nào để tách.");
  }

  const src = await loadPdfDoc(bytes);
  const totalPages = src.getPageCount();
  const indices: number[] = [];

  for (const num of pageNumbersOneBased) {
    if (!Number.isInteger(num) || num < 1 || num > totalPages) {
      throw new Error(`Trang ${num} nằm ngoài phạm vi tài liệu (1–${totalPages}).`);
    }
    indices.push(num - 1);
  }

  const target = await PDFDocument.create();
  const copied = await target.copyPages(src, indices);
  for (const page of copied) {
    target.addPage(page);
  }

  return target.save();
}

export async function rotatePdfPages(
  bytes: Uint8Array,
  angleDelta: 90 | 180 | 270,
  pageNumbersOneBased?: number[]
): Promise<Uint8Array> {
  const doc = await loadPdfDoc(bytes);
  const pages = doc.getPages();
  const totalPages = pages.length;

  const targetIndices =
    pageNumbersOneBased && pageNumbersOneBased.length > 0
      ? pageNumbersOneBased.map((num) => {
          if (!Number.isInteger(num) || num < 1 || num > totalPages) {
            throw new Error(`Trang ${num} nằm ngoài phạm vi tài liệu (1–${totalPages}).`);
          }
          return num - 1;
        })
      : pages.map((_, i) => i);

  for (const idx of targetIndices) {
    const page = pages[idx];
    const current = page.getRotation().angle;
    const next = ((current + angleDelta) % 360 + 360) % 360;
    page.setRotation(degrees(next));
  }

  return doc.save();
}

function clamp01(value: number): number {
  return Math.max(0, Math.min(1, value));
}

export async function embedSignatureImage(
  bytes: Uint8Array,
  options: SignaturePlacementOptions
): Promise<Uint8Array> {
  const doc = await loadPdfDoc(bytes);
  const totalPages = doc.getPageCount();

  if (
    !Number.isInteger(options.pageNumberOneBased) ||
    options.pageNumberOneBased < 1 ||
    options.pageNumberOneBased > totalPages
  ) {
    throw new Error(
      `Trang ${options.pageNumberOneBased} nằm ngoài phạm vi tài liệu (1–${totalPages}).`
    );
  }

  let embeddedImage;
  try {
    embeddedImage =
      options.mimeType === "image/png"
        ? await doc.embedPng(options.imageBytes)
        : await doc.embedJpg(options.imageBytes);
  } catch {
    throw new Error(
      "Không thể nhúng ảnh chữ ký. Vui lòng chọn tệp PNG hoặc JPG hợp lệ."
    );
  }

  const page = doc.getPage(options.pageNumberOneBased - 1);
  const box = page.getCropBox() ?? page.getMediaBox();
  const x0 = box.x;
  const y0 = box.y;
  const W = box.width;
  const H = box.height;
  const rot = ((page.getRotation().angle % 360) + 360) % 360;

  const xPct = clamp01(options.xPct);
  const yPct = clamp01(options.yPct);
  const wPct = Math.max(0.01, Math.min(1 - xPct, options.widthPct));
  const hPct = Math.max(0.01, Math.min(1 - yPct, options.heightPct));
  const opacity = options.opacity ?? 1;

  if (rot === 90) {
    page.drawImage(embeddedImage, {
      x: x0 + (yPct + hPct) * W,
      y: y0 + xPct * H,
      width: wPct * H,
      height: hPct * W,
      rotate: degrees(90),
      opacity,
    });
  } else if (rot === 180) {
    page.drawImage(embeddedImage, {
      x: x0 + (1 - xPct) * W,
      y: y0 + (yPct + hPct) * H,
      width: wPct * W,
      height: hPct * H,
      rotate: degrees(180),
      opacity,
    });
  } else if (rot === 270) {
    page.drawImage(embeddedImage, {
      x: x0 + (1 - yPct - hPct) * W,
      y: y0 + (1 - xPct) * H,
      width: wPct * H,
      height: hPct * W,
      rotate: degrees(270),
      opacity,
    });
  } else {
    page.drawImage(embeddedImage, {
      x: x0 + xPct * W,
      y: y0 + (1 - yPct - hPct) * H,
      width: wPct * W,
      height: hPct * H,
      rotate: degrees(0),
      opacity,
    });
  }

  return doc.save();
}
