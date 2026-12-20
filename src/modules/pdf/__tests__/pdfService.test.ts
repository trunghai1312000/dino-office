import { describe, expect, it } from "vitest";
import { PDFDocument, degrees } from "pdf-lib";
import {
  embedSignatureImage,
  getPdfPageCount,
  mergePdfBuffers,
  parsePageRanges,
  rotatePdfPages,
  splitPdfBuffer,
} from "@/modules/pdf/pdfService";

// Minimal valid 1x1 transparent PNG
const TRANSPARENT_1X1_PNG = Uint8Array.from(
  atob(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="
  ),
  (c) => c.charCodeAt(0)
);

async function createSamplePdf(
  sizes: Array<[number, number]>,
  rotationDeg = 0
): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  for (const [w, h] of sizes) {
    const page = doc.addPage([w, h]);
    if (rotationDeg !== 0) {
      page.setRotation(degrees(rotationDeg));
    }
  }
  return doc.save();
}

describe("parsePageRanges", () => {
  it("parses single pages, ranges, and deduplicates preserving order", () => {
    expect(parsePageRanges("1-3, 5", 10)).toEqual({ pages: [1, 2, 3, 5] });
    expect(parsePageRanges("3, 1-2, 2, 5-6; 1", 10)).toEqual({
      pages: [3, 1, 2, 5, 6],
    });
  });

  it("rejects empty, invalid, reversed, and out-of-bounds ranges", () => {
    expect(parsePageRanges("", 5).error).toBeTruthy();
    expect(parsePageRanges("abc", 5).error).toBeTruthy();
    expect(parsePageRanges("1-a", 5).error).toBeTruthy();
    expect(parsePageRanges("4-2", 5).error).toBeTruthy();
    expect(parsePageRanges("0", 5).error).toBeTruthy();
    expect(parsePageRanges("6", 5).error).toBeTruthy();
    expect(parsePageRanges("2-9", 5).error).toBeTruthy();
  });
});

describe("mergePdfBuffers", () => {
  it("merges multiple PDFs in order and combines page counts", async () => {
    const pdfA = await createSamplePdf([
      [595, 842],
      [595, 842],
    ]);
    const pdfB = await createSamplePdf([
      [400, 600],
      [500, 700],
      [600, 800],
    ]);

    const merged = await mergePdfBuffers([pdfA, pdfB]);
    expect(await getPdfPageCount(merged)).toBe(5);

    const doc = await PDFDocument.load(merged);
    expect(doc.getPage(0).getSize()).toEqual({ width: 595, height: 842 });
    expect(doc.getPage(2).getSize()).toEqual({ width: 400, height: 600 });
    expect(doc.getPage(4).getSize()).toEqual({ width: 600, height: 800 });
  });

  it("throws when fewer than 2 PDFs are provided", async () => {
    const pdfA = await createSamplePdf([[595, 842]]);
    await expect(mergePdfBuffers([pdfA])).rejects.toThrow();
  });
});

describe("splitPdfBuffer", () => {
  it("extracts requested subset of pages preserving dimensions", async () => {
    const src = await createSamplePdf([
      [300, 400],
      [350, 450],
      [400, 500],
      [450, 550],
      [500, 600],
    ]);

    const split = await splitPdfBuffer(src, [2, 5]);
    expect(await getPdfPageCount(split)).toBe(2);

    const doc = await PDFDocument.load(split);
    expect(doc.getPage(0).getSize()).toEqual({ width: 350, height: 450 });
    expect(doc.getPage(1).getSize()).toEqual({ width: 500, height: 600 });
  });
});

describe("rotatePdfPages", () => {
  it("rotates specific page and accumulates rotation mod 360", async () => {
    const src = await createSamplePdf([
      [595, 842],
      [595, 842],
    ]);

    const step1 = await rotatePdfPages(src, 90, [1]);
    let doc = await PDFDocument.load(step1);
    expect(doc.getPage(0).getRotation().angle).toBe(90);
    expect(doc.getPage(1).getRotation().angle).toBe(0);

    const step2 = await rotatePdfPages(step1, 270);
    doc = await PDFDocument.load(step2);
    expect(doc.getPage(0).getRotation().angle).toBe(0);
    expect(doc.getPage(1).getRotation().angle).toBe(270);
  });
});

describe("embedSignatureImage", () => {
  it("embeds transparent PNG onto unrotated and rotated pages cleanly", async () => {
    for (const rot of [0, 90, 180, 270]) {
      const src = await createSamplePdf([[595, 842]], rot);
      const signed = await embedSignatureImage(src, {
        pageNumberOneBased: 1,
        imageBytes: TRANSPARENT_1X1_PNG,
        mimeType: "image/png",
        xPct: 0.6,
        yPct: 0.7,
        widthPct: 0.25,
        heightPct: 0.1,
      });

      expect(signed.byteLength).toBeGreaterThan(src.byteLength);
      expect(await getPdfPageCount(signed)).toBe(1);
    }
  });
});
