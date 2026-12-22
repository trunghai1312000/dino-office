import fs from "node:fs";
import path from "node:path";
import { PDFDocument } from "pdf-lib";
import type * as pdfjsLib from "pdfjs-dist";
import { describe, expect, it } from "vitest";
import * as XLSX from "xlsx";
import { importDocxBytesToHtml, loadDocxTabBytes } from "@/modules/docx/docxService";
import { deleteParsedDocForTab } from "@/modules/docx/docxEngineBridge";
import { useAppStore } from "@/store/useAppStore";
import {
  burnAllPdfOverlays,
  readPdfAcroFormFields,
  savePdfAcroFormValues,
  scanSensitivePatternsInPdf,
} from "@/modules/pdf/features/pdfAnnotationsEngine";
import {
  convertPdfToDocxBytes,
  convertPdfToDocxDetailed,
  convertPdfToXlsxBytes,
  convertPdfToXlsxDetailed,
  detectTableRowsFromLines,
  splitLineIntoCells,
  type PdfPageLine,
} from "@/modules/pdf/features/pdfConvertEngine";
import {
  extractOcrLinesFromTesseractData,
  ocrLinesToPdfPageLines,
} from "@/modules/pdf/features/pdfOcrEngine";
import {
  ctcGreedyDecode,
  extractBoxesFromProbMap,
  suppressRedStampOnImageData,
} from "@/modules/pdf/features/pdfPaddleOcrEngine";
import {
  isValidVietnameseSyllable,
  normalizeVietnameseText,
  repairVietnameseOcrLine,
} from "@/modules/pdf/features/viPostProcessor";
import { analyzePageLayout } from "@/modules/pdf/features/pdfLayoutAnalyzer";
import {
  applyBatesNumbering,
  applyStampWatermarkHf,
  attachFileToPdf,
  compareTwoPdfsText,
  cropPdfPages,
  formatMeasuredDistance,
  readPdfMetadata,
  updatePdfMetadata,
} from "@/modules/pdf/features/pdfProEngine";

async function createSamplePdf(pageCount = 2): Promise<Uint8Array> {
  const doc = await PDFDocument.create();
  for (let i = 0; i < pageCount; i++) {
    doc.addPage([595.28, 841.89]);
  }
  return doc.save();
}

function createMockPdfDoc(
  pages: Array<
    Array<{
      str: string;
      x: number;
      y: number;
      width?: number;
      height?: number;
    }>
  >
): pdfjsLib.PDFDocumentProxy {
  return {
    numPages: pages.length,
    getPage: async (pageNum: number) => {
      const items = pages[pageNum - 1] ?? [];
      return {
        getViewport: ({ scale }: { scale: number }) => ({
          width: 595.28 * scale,
          height: 841.89 * scale,
        }),
        getTextContent: async () => ({
          items: items.map((it) => ({
            str: it.str,
            transform: [it.height ?? 11, 0, 0, it.height ?? 11, it.x, it.y],
            width: it.width ?? it.str.length * 6,
            height: it.height ?? 11,
          })),
        }),
      };
    },
  } as unknown as pdfjsLib.PDFDocumentProxy;
}

describe("Phase 3A — PDF convert engine (DOCX / XLSX)", () => {
  it.each(["D:\\Báo cáo.docx", null])("mở ngay nội dung Word từ PDF khi đường dẫn là %s", async (filePath) => {
    const pdf = createMockPdfDoc([[
      { str: "Báo cáo tháng", x: 50, y: 750, width: 120, height: 14 },
    ]]);
    const bytes = await convertPdfToDocxBytes(pdf);
    const store = useAppStore.getState;
    await store().openBufferAsDocxTab(bytes, filePath, "Báo cáo.docx");
    const tab = store().openTabs.find((item) => item.id === store().activeTabId)!;
    try {
      expect(store().activeView).toBe("docx");
      expect(tab.isDirty).toBe(!filePath);
      const source = await loadDocxTabBytes(tab);
      expect(source).toBe(bytes);
      const doc = await importDocxBytesToHtml(source!, tab.id);
      expect(doc.html).toContain("Báo cáo tháng");
    } finally {
      deleteParsedDocForTab(tab.id);
      store().closeTab(tab.id);
    }
  });

  it("mở bản chuyển đổi mới và bảo toàn bản nháp đã sửa cùng tên", async () => {
    const store = useAppStore.getState;
    const path = "D:\\Báo cáo.docx";
    const open = (value: number) => store().openBufferAsDocxTab(new Uint8Array([value]), path, "Báo cáo.docx");
    await open(1);
    const id = store().activeTabId!;
    store().updateTabDraftContent(id, "<p>Nội dung cũ</p>");
    store().markTabDirty(id, false);
    await open(2);
    expect(store().openTabs.find(t => t.id === id)?.draftContent).toBeUndefined();
    store().updateTabDraftContent(id, "<p>Chưa lưu</p>");
    await open(3);
    const newId = store().activeTabId!;
    expect(newId).not.toBe(id);
    expect(store().openTabs.find(t => t.id === id)).toMatchObject({
      filePath: null, isDirty: true, draftContent: "<p>Chưa lưu</p>",
    });
    expect(await loadDocxTabBytes(store().openTabs.find(t => t.id === newId)!)).toEqual(new Uint8Array([3]));
    store().closeTab(newId);
    store().closeTab(id);
  });

  it("splits wide horizontal gaps into separate table cells", () => {
    const line: PdfPageLine = {
      y: 700,
      fontSize: 11,
      text: "Họ tên Phòng ban Lương",
      spans: [
        { str: "Họ tên", x: 50, y: 700, width: 40, height: 11 },
        { str: "Phòng ban", x: 180, y: 700, width: 60, height: 11 },
        { str: "Lương", x: 340, y: 700, width: 35, height: 11 },
      ],
    };
    expect(splitLineIntoCells(line)).toEqual(["Họ tên", "Phòng ban", "Lương"]);
  });

  it("detects heading, paragraph, and multi-row table blocks", () => {
    const lines: PdfPageLine[] = [
      {
        y: 780,
        fontSize: 18,
        text: "BÁO CÁO QUÝ I",
        spans: [{ str: "BÁO CÁO QUÝ I", x: 50, y: 780, width: 150, height: 18 }],
      },
      {
        y: 740,
        fontSize: 11,
        text: "Nội dung tổng hợp tình hình hoạt động.",
        spans: [{ str: "Nội dung tổng hợp tình hình hoạt động.", x: 50, y: 740, width: 220, height: 11 }],
      },
      {
        y: 700,
        fontSize: 11,
        text: "STT Tên mục",
        spans: [
          { str: "STT", x: 50, y: 700, width: 24, height: 11 },
          { str: "Tên mục", x: 160, y: 700, width: 55, height: 11 },
        ],
      },
      {
        y: 680,
        fontSize: 11,
        text: "1 Hoàn thành",
        spans: [
          { str: "1", x: 50, y: 680, width: 8, height: 11 },
          { str: "Hoàn thành", x: 160, y: 680, width: 70, height: 11 },
        ],
      },
    ];
    const blocks = detectTableRowsFromLines(lines);
    expect(blocks.map((b) => b.kind)).toEqual(["heading", "paragraph", "table"]);
    expect(blocks[2]?.rows).toEqual([
      ["STT", "Tên mục"],
      ["1", "Hoàn thành"],
    ]);
  });

  it("converts mock PDF with Vietnamese text & 2x2 table to valid DOCX and XLSX bytes", async () => {
    const mockDoc = createMockPdfDoc([
      [
        { str: "BÁO CÁO DOANH THU", x: 50, y: 780, width: 180, height: 18 },
        { str: "Mặt hàng", x: 50, y: 720, width: 60, height: 11 },
        { str: "Số lượng", x: 220, y: 720, width: 60, height: 11 },
        { str: "Bút bi", x: 50, y: 700, width: 45, height: 11 },
        { str: "120", x: 220, y: 700, width: 24, height: 11 },
      ],
    ]);

    const docxBytes = await convertPdfToDocxBytes(mockDoc);
    expect(docxBytes.byteLength).toBeGreaterThan(1000);
    // OOXML .docx is a ZIP archive starting with "PK"
    expect(docxBytes[0]).toBe(0x50);
    expect(docxBytes[1]).toBe(0x4b);

    const xlsxBytes = await convertPdfToXlsxBytes(mockDoc, { mergeSheets: true });
    expect(xlsxBytes.byteLength).toBeGreaterThan(500);
    const wb = XLSX.read(xlsxBytes, { type: "array" });
    expect(wb.SheetNames).toContain("Du lieu PDF");
    const rows = XLSX.utils.sheet_to_json<string[]>(wb.Sheets["Du lieu PDF"]!, {
      header: 1,
    });
    expect(rows[0]).toEqual(["BÁO CÁO DOANH THU"]);
    expect(rows[1]).toEqual(["Mặt hàng", "Số lượng"]);
    expect(rows[2]).toEqual(["Bút bi", "120"]);
  });
});

describe("Phase 3B — PDF annotations, redaction, and AcroForm", () => {
  it("burns highlight, underline, strikeout, ink, redaction, and new AcroForm fields", async () => {
    const base = await createSamplePdf(1);
    const burned = await burnAllPdfOverlays(base, {
      markups: [
        {
          id: "m1",
          page: 1,
          kind: "highlight",
          xPct: 0.1,
          yPct: 0.1,
          wPct: 0.3,
          hPct: 0.04,
          color: "#FACC15",
        },
        {
          id: "m2",
          page: 1,
          kind: "underline",
          xPct: 0.1,
          yPct: 0.2,
          wPct: 0.25,
          hPct: 0.03,
          color: "#2563EB",
        },
        {
          id: "m3",
          page: 1,
          kind: "strikeout",
          xPct: 0.1,
          yPct: 0.3,
          wPct: 0.25,
          hPct: 0.03,
          color: "#EF4444",
        },
      ],
      strokes: [
        {
          id: "s1",
          page: 1,
          kind: "pen",
          color: "#0F172A",
          width: 2.5,
          points: [
            { xPct: 0.2, yPct: 0.4 },
            { xPct: 0.35, yPct: 0.45 },
          ],
        },
      ],
      redactions: [
        {
          id: "r1",
          page: 1,
          xPct: 0.5,
          yPct: 0.1,
          wPct: 0.2,
          hPct: 0.04,
          reason: "CCCD/CMND",
        },
      ],
      newFormFields: [
        {
          id: "f1",
          page: 1,
          kind: "text",
          name: "ho_ten",
          xPct: 0.1,
          yPct: 0.5,
          wPct: 0.3,
          hPct: 0.04,
          value: "Nguyen Van A",
          checked: false,
        },
        {
          id: "f2",
          page: 1,
          kind: "checkbox",
          name: "dong_y",
          xPct: 0.1,
          yPct: 0.6,
          wPct: 0.04,
          hPct: 0.03,
          value: "",
          checked: true,
        },
      ],
    });

    expect(burned.byteLength).toBeGreaterThan(base.byteLength);

    const fields = await readPdfAcroFormFields(burned);
    expect(fields.find((f) => f.name === "ho_ten")?.value).toBe("Nguyen Van A");
    expect(fields.find((f) => f.name === "dong_y")?.checked).toBe(true);

    const updated = await savePdfAcroFormValues(burned, {
      ho_ten: { value: "Tran Thi B" },
      dong_y: { checked: false },
    });
    const after = await readPdfAcroFormFields(updated);
    expect(after.find((f) => f.name === "ho_ten")?.value).toBe("Tran Thi B");
    expect(after.find((f) => f.name === "dong_y")?.checked).toBe(false);
  });

  it("auto-scans Vietnamese sensitive patterns (CCCD, phone, email, date)", async () => {
    const mockDoc = createMockPdfDoc([
      [
        {
          str: "CCCD 079200001234 SDT 0912345678 email a@b.vn ngay 15/06/2026",
          x: 50,
          y: 700,
          width: 400,
          height: 11,
        },
      ],
    ]);
    const rects = await scanSensitivePatternsInPdf(mockDoc, {
      cccd: true,
      phone: true,
      email: true,
      date: true,
    });
    const reasons = new Set(rects.map((r) => r.reason));
    expect(reasons.has("CCCD/CMND")).toBe(true);
    expect(reasons.has("SĐT")).toBe(true);
    expect(reasons.has("Email")).toBe(true);
    expect(reasons.has("Ngày")).toBe(true);
  });
});

describe("Phase 3C — Pro PDF tools", () => {
  it("crops page margins accurately in points", async () => {
    const base = await createSamplePdf(1);
    const cropped = await cropPdfPages(base, {
      topMm: 10,
      bottomMm: 10,
      leftMm: 20,
      rightMm: 20,
    });
    const doc = await PDFDocument.load(cropped);
    const box = doc.getPage(0).getCropBox();
    const mmToPt = 72 / 25.4;
    expect(box.x).toBeCloseTo(20 * mmToPt, 1);
    expect(box.y).toBeCloseTo(10 * mmToPt, 1);
    expect(box.width).toBeCloseTo(595.28 - 40 * mmToPt, 1);
    expect(box.height).toBeCloseTo(841.89 - 20 * mmToPt, 1);
  });

  it("updates, reads, and sanitizes PDF metadata", async () => {
    const base = await createSamplePdf(2);
    const withMeta = await updatePdfMetadata(base, {
      title: "Bao cao nam 2026",
      author: "Nguyen Trung Hai",
      subject: "Tai lieu noi bo",
      keywords: "bao cao, 2026",
    });
    const info = await readPdfMetadata(withMeta);
    expect(info.title).toBe("Bao cao nam 2026");
    expect(info.author).toBe("Nguyen Trung Hai");
    expect(info.pageCount).toBe(2);

    const cleanBytes = await updatePdfMetadata(withMeta, {}, true);
    const cleanInfo = await readPdfMetadata(cleanBytes);
    expect(cleanInfo.title).toBe("");
    expect(cleanInfo.author).toBe("");
    expect(cleanInfo.subject).toBe("");
    expect(cleanInfo.keywords).toBe("");
  });

  it("attaches embedded files, applies Bates numbering & stamp/watermark fallback", async () => {
    const base = await createSamplePdf(2);
    const attached = await attachFileToPdf(base, {
      name: "ghi-chu.txt",
      bytes: new TextEncoder().encode("Xin chao VN-Office"),
      mimeType: "text/plain",
    });
    expect(attached.byteLength).toBeGreaterThan(base.byteLength);

    const bates = await applyBatesNumbering(base, {
      prefix: "HS-",
      startNumber: 1,
      digits: 6,
      suffix: "",
      corner: "bottom-right",
    });
    expect(bates.byteLength).toBeGreaterThan(base.byteLength);

    const stamped = await applyStampWatermarkHf(base, {
      kind: "stamp",
      text: "DA DUYET",
      color: "#DC2626",
      opacity: 0.85,
    });
    expect(stamped.byteLength).toBeGreaterThan(base.byteLength);

    const watermarked = await applyStampWatermarkHf(base, {
      kind: "watermark",
      text: "NOI BO",
      opacity: 0.25,
    });
    expect(watermarked.byteLength).toBeGreaterThan(base.byteLength);
  });

  it("formats measured distance according to scale ratio and unit", () => {
    // 1 inch = 72 pt = 25.4 mm
    expect(formatMeasuredDistance(72, 0, 595.28, 595.28, 1, "mm")).toBe("25.4 mm");
    expect(formatMeasuredDistance(72, 0, 595.28, 595.28, 1, "in")).toBe("1.00 in");
    expect(formatMeasuredDistance(72, 0, 595.28, 595.28, 10, "cm")).toBe("25.40 cm");
    expect(formatMeasuredDistance(72, 0, 595.28, 595.28, 100, "m")).toBe("2.540 m");
  });

  it("compares text differences between two PDFs page by page", async () => {
    const docA = createMockPdfDoc([
      [{ str: "Tổng kinh phí 100 triệu", x: 50, y: 700, height: 12 }],
    ]);
    const docB = createMockPdfDoc([
      [{ str: "Tổng kinh phí 150 triệu", x: 50, y: 700, height: 12 }],
    ]);
    const diff = await compareTwoPdfsText(docA, docB);
    expect(diff).toHaveLength(1);
    expect(diff[0]?.hasChanges).toBe(true);
    expect(diff[0]?.chunks.some((c) => c.kind === "del")).toBe(true);
    expect(diff[0]?.chunks.some((c) => c.kind === "ins")).toBe(true);
  });
});

describe("Offline Vietnamese OCR (PDF → Word / Excel)", () => {
  it("maps OCR pixel boxes into PDF point space while preserving multi-word columns", () => {
    const ocrLines = extractOcrLinesFromTesseractData({
      blocks: [
        {
          paragraphs: [
            {
              lines: [
                {
                  text: "Họ tên    Chức vụ",
                  bbox: { x0: 100, y0: 200, x1: 900, y1: 240 },
                  words: [
                    { text: "Họ", bbox: { x0: 100, y0: 200, x1: 145, y1: 240 } },
                    { text: "tên", bbox: { x0: 155, y0: 200, x1: 205, y1: 240 } },
                    { text: "Chức", bbox: { x0: 500, y0: 200, x1: 580, y1: 240 } },
                    { text: "vụ", bbox: { x0: 590, y0: 200, x1: 630, y1: 240 } },
                  ],
                },
              ],
            },
          ],
        },
      ],
    });
    expect(ocrLines).toHaveLength(1);
    const pdfLines = ocrLinesToPdfPageLines(ocrLines, 1200, 1600, 600, 800);
    expect(pdfLines).toHaveLength(1);
    expect(pdfLines[0]?.y).toBeCloseTo(800 - 240 * 0.5, 1);
    expect(splitLineIntoCells(pdfLines[0]!)).toEqual(["Họ tên", "Chức vụ"]);
  });

  it("automatically invokes ocrRunner on scanned PDFs for DOCX and XLSX", async () => {
    const scannedMock = createMockPdfDoc([[], []]);
    let calls = 0;
    const ocrRunner = async (pageNum: number): Promise<PdfPageLine[]> => {
      calls += 1;
      if (pageNum === 1) {
        return [
          {
            y: 760,
            fontSize: 18,
            text: "TIÊU ĐỀ SCAN",
            spans: [{ str: "TIÊU ĐỀ SCAN", x: 50, y: 760, width: 140, height: 18 }],
          },
          {
            y: 720,
            fontSize: 11,
            text: "STT Nội dung",
            spans: [
              { str: "STT", x: 50, y: 720, width: 24, height: 11 },
              { str: "Nội dung", x: 180, y: 720, width: 60, height: 11 },
            ],
          },
          {
            y: 700,
            fontSize: 11,
            text: "1 Đã ký duyệt",
            spans: [
              { str: "1", x: 50, y: 700, width: 8, height: 11 },
              { str: "Đã ký duyệt", x: 180, y: 700, width: 70, height: 11 },
            ],
          },
        ];
      }
      return [];
    };

    const docxRes = await convertPdfToDocxDetailed(scannedMock, { ocrRunner });
    expect(calls).toBe(2);
    expect(docxRes.stats.ocrPages).toBe(1);
    expect(docxRes.stats.emptyPages).toBe(1);
    expect(docxRes.bytes[0]).toBe(0x50);
    expect(docxRes.bytes[1]).toBe(0x4b);

    const xlsxRes = await convertPdfToXlsxDetailed(scannedMock, {
      ocrRunner,
      mergeSheets: true,
    });
    expect(xlsxRes.stats.ocrPages).toBe(1);
    const wb = XLSX.read(xlsxRes.bytes, { type: "array" });
    const rows = XLSX.utils.sheet_to_json<string[]>(wb.Sheets["Du lieu PDF"]!, {
      header: 1,
    });
    expect(rows[0]).toEqual(["TIÊU ĐỀ SCAN"]);
    expect(rows[1]).toEqual(["STT", "Nội dung"]);
  });

  it("bundles required offline Tesseract + PaddleOCR/VieSVTR ONNX assets under public/ocr/", () => {
    const ocrDir = path.resolve(process.cwd(), "public", "ocr");
    expect(fs.existsSync(path.join(ocrDir, "worker.min.js"))).toBe(true);
    expect(fs.existsSync(path.join(ocrDir, "lang", "vie.traineddata.gz"))).toBe(true);
    expect(fs.existsSync(path.join(ocrDir, "lang", "eng.traineddata.gz"))).toBe(true);
    const coreFiles = fs.readdirSync(path.join(ocrDir, "core"));
    expect(coreFiles.some((f) => f.endsWith(".wasm.js"))).toBe(true);

    // PaddleOCR v5 Det + VieSVTR Vietnamese Rec + ORT WASM
    expect(fs.existsSync(path.join(ocrDir, "paddle", "det.onnx"))).toBe(true);
    expect(fs.existsSync(path.join(ocrDir, "paddle", "rec_vi.onnx"))).toBe(true);
    const dictRaw = fs.readFileSync(path.join(ocrDir, "paddle", "dict_vi.txt"), "utf8");
    expect(Array.from(dictRaw).length).toBe(229);
    const ortFiles = fs.readdirSync(path.join(ocrDir, "ort"));
    expect(ortFiles.some((f) => f.endsWith(".wasm"))).toBe(true);
  });
});

describe("Chặng 1 (A+B) — PaddleOCR DBNet/CTC, Vietnamese Post-Processor & Layout Analyzer", () => {
  it("extracts sorted text boxes from a DBNet probability map", () => {
    const w = 100;
    const h = 100;
    const prob = new Float32Array(w * h);
    // Top line blob
    for (let y = 10; y < 22; y++) {
      for (let x = 10; x < 60; x++) prob[y * w + x] = 0.85;
    }
    // Bottom line blob
    for (let y = 50; y < 62; y++) {
      for (let x = 15; x < 70; x++) prob[y * w + x] = 0.9;
    }
    const boxes = extractBoxesFromProbMap(prob, w, h, {
      scaleX: 2,
      scaleY: 2,
      maxWidth: 200,
      maxHeight: 200,
    });
    expect(boxes).toHaveLength(2);
    expect(boxes[0]!.y0).toBeLessThan(boxes[1]!.y0);
    expect(boxes[0]!.x1).toBeGreaterThan(boxes[0]!.x0 + 80);
  });

  it("decodes greedy CTC logits with Vietnamese dictionary and blank collapse", () => {
    const dict = ["Đ", "ạ", "t", " "];
    // numClasses = 5: 0=blank, 1='Đ', 2='ạ', 3='t', 4=' '
    const seq = [1, 1, 0, 2, 0, 3, 3];
    const logits = new Float32Array(seq.length * 5);
    seq.forEach((cls, t) => {
      logits[t * 5 + cls] = 10;
    });
    const decoded = ctcGreedyDecode(logits, seq.length, 5, dict);
    expect(decoded.text).toBe("Đạt");
    expect(decoded.confidence).toBeGreaterThan(0.95);
  });

  it("normalizes Vietnamese tone placement and repairs conservative OCR errors", () => {
    expect(normalizeVietnameseText("Cộng hoà ,  xã hội")).toBe("Cộng hòa, xã hội");
    expect(normalizeVietnameseText("quý khách hàng")).toBe("quý khách hàng");
    expect(isValidVietnameseSyllable("nghiệp")).toBe(true);
    expect(isValidVietnameseSyllable("ngha")).toBe(false);
    expect(repairVietnameseOcrLine("Ngày l3/0l/2O26 đạt 1O0%")).toBe(
      "Ngày 13/01/2026 đạt 100%"
    );
    expect(repairVietnameseOcrLine("Dồng chí dơn vị UBND")).toBe(
      "Đồng chí đơn vị UBND"
    );
  });

  it("analyzes structured Vietnamese administrative document layout accurately", () => {
    const lines: PdfPageLine[] = [
      {
        y: 780,
        fontSize: 11,
        text: "ĐẢNG BỘ PHÒNG KỸ THUẬT CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",
        spans: [
          { str: "ĐẢNG BỘ PHÒNG KỸ THUẬT", x: 50, y: 780, width: 170, height: 11 },
          { str: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", x: 300, y: 780, width: 250, height: 11 },
        ],
      },
      {
        y: 760,
        fontSize: 11,
        text: "CHI BỘ 5 Độc lập - Tự do - Hạnh phúc",
        spans: [
          { str: "CHI BỘ 5", x: 90, y: 760, width: 70, height: 11 },
          { str: "Độc lập - Tự do - Hạnh phúc", x: 340, y: 760, width: 170, height: 11 },
        ],
      },
      {
        y: 690,
        fontSize: 15,
        text: "BÁO CÁO",
        spans: [{ str: "BÁO CÁO", x: 255, y: 690, width: 85, height: 15 }],
      },
      {
        y: 668,
        fontSize: 13,
        text: "Kết quả công tác năm 2026",
        spans: [{ str: "Kết quả công tác năm 2026", x: 215, y: 668, width: 165, height: 13 }],
      },
      {
        y: 620,
        fontSize: 12,
        text: "I. KẾT QUẢ THỰC HIỆN",
        spans: [{ str: "I. KẾT QUẢ THỰC HIỆN", x: 60, y: 620, width: 160, height: 12 }],
      },
      {
        y: 595,
        fontSize: 12,
        text: "1. Công tác chuyên môn",
        spans: [{ str: "1. Công tác chuyên môn", x: 60, y: 595, width: 160, height: 12 }],
      },
      {
        y: 572,
        fontSize: 12,
        text: "Trong năm 2026 đơn vị đã hoàn thành vượt mức toàn bộ các chỉ tiêu kế hoạch được",
        spans: [
          {
            str: "Trong năm 2026 đơn vị đã hoàn thành vượt mức toàn bộ các chỉ tiêu kế hoạch được",
            x: 90,
            y: 572,
            width: 450,
            height: 12,
          },
        ],
      },
      {
        y: 554,
        fontSize: 12,
        text: "cấp trên giao và đảm bảo chất lượng chuyên môn cao.",
        spans: [
          {
            str: "cấp trên giao và đảm bảo chất lượng chuyên môn cao.",
            x: 60,
            y: 554,
            width: 320,
            height: 12,
          },
        ],
      },
      {
        y: 525,
        fontSize: 12,
        text: "- Triển khai chuyển đổi số toàn diện.",
        spans: [
          { str: "- Triển khai chuyển đổi số toàn diện.", x: 60, y: 525, width: 220, height: 12 },
        ],
      },
      {
        y: 480,
        fontSize: 11,
        text: "STT Nội dung",
        spans: [
          { str: "STT", x: 60, y: 480, width: 30, height: 11 },
          { str: "Nội dung", x: 200, y: 480, width: 100, height: 11 },
        ],
      },
      {
        y: 460,
        fontSize: 11,
        text: "1 Hoàn thành",
        spans: [
          { str: "1", x: 60, y: 460, width: 15, height: 11 },
          { str: "Hoàn thành", x: 200, y: 460, width: 100, height: 11 },
        ],
      },
      {
        y: 150,
        fontSize: 11,
        text: "Nơi nhận: TRƯỞNG PHÒNG",
        spans: [
          { str: "Nơi nhận:", x: 60, y: 150, width: 65, height: 11 },
          { str: "TRƯỞNG PHÒNG", x: 370, y: 150, width: 120, height: 11 },
        ],
      },
      {
        y: 132,
        fontSize: 11,
        text: "- Lưu VT Nguyễn Văn A",
        spans: [
          { str: "- Lưu VT", x: 60, y: 132, width: 60, height: 11 },
          { str: "Nguyễn Văn A", x: 380, y: 132, width: 100, height: 11 },
        ],
      },
    ];

    const blocks = analyzePageLayout(lines, 595.28, 841.89, {
      isFirstPage: true,
      isLastPage: true,
    });
    const kinds = blocks.map((b) => b.kind);
    expect(kinds).toContain("header-two-col");
    expect(kinds).toContain("doc-title");
    expect(kinds).toContain("heading");
    expect(kinds).toContain("paragraph");
    expect(kinds).toContain("list-item");
    expect(kinds).toContain("table");
    expect(kinds).toContain("signature-two-col");

    const title = blocks.find((b) => b.kind === "doc-title");
    expect(title?.kind === "doc-title" && title.subtitle).toBe(
      "Kết quả công tác năm 2026"
    );

    const para = blocks.find((b) => b.kind === "paragraph");
    expect(para?.kind === "paragraph" && para.firstLineIndent).toBe(true);
    expect(
      para?.kind === "paragraph" &&
        para.text.includes("chỉ tiêu kế hoạch được cấp trên giao")
    ).toBe(true);
  });

  it("suppresses saturated red stamp ink pixels while preserving dark text and white paper", () => {
    const rgba = new Uint8ClampedArray([
      210, 45, 50, 255, // red stamp -> should turn white
      25, 25, 28, 255, // black text -> keep
      250, 250, 250, 255, // white paper -> keep
    ]);
    suppressRedStampOnImageData(rgba);
    expect([rgba[0], rgba[1], rgba[2]]).toEqual([255, 255, 255]);
    expect([rgba[4], rgba[5], rgba[6]]).toEqual([25, 25, 28]);
    expect([rgba[8], rgba[9], rgba[10]]).toEqual([250, 250, 250]);
  });

  it("handles real scanned công văn: multi-line title, no false headings, clean signature block", () => {
    const lines: PdfPageLine[] = [
      {
        y: 775,
        fontSize: 11,
        text: "CÔNG AN TỈNH BÌNH DƯƠNG CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",
        spans: [
          { str: "CÔNG AN TỈNH BÌNH DƯƠNG", x: 50, y: 775, width: 170, height: 11 },
          { str: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", x: 290, y: 775, width: 255, height: 11 },
        ],
      },
      {
        y: 755,
        fontSize: 11,
        text: "Số: 14/BC-PA06 Độc lập - Tự do - Hạnh phúc",
        spans: [
          { str: "Số: 14/BC-PA06", x: 75, y: 755, width: 110, height: 11 },
          { str: "Độc lập - Tự do - Hạnh phúc", x: 335, y: 755, width: 175, height: 11 },
        ],
      },
      {
        y: 695,
        fontSize: 14,
        text: "BÁO CÁO",
        spans: [{ str: "BÁO CÁO", x: 260, y: 695, width: 75, height: 14 }],
      },
      {
        y: 676,
        fontSize: 12,
        text: "Tổng kết 10 năm thực hiện quy định số 164-QĐ/TW ngày 01/2/2013 của Bộ",
        spans: [
          {
            str: "Tổng kết 10 năm thực hiện quy định số 164-QĐ/TW ngày 01/2/2013 của Bộ",
            x: 110,
            y: 676,
            width: 390,
            height: 12,
          },
        ],
      },
      {
        y: 658,
        fontSize: 15, // artificially taller DBNet box should NOT split out as heading
        text: "Chính trị về chế độ bồi dưỡng, cập nhật kiến thức đối với cán bộ lãnh đạo,",
        spans: [
          {
            str: "Chính trị về chế độ bồi dưỡng, cập nhật kiến thức đối với cán bộ lãnh đạo,",
            x: 105,
            y: 658,
            width: 400,
            height: 15,
          },
        ],
      },
      {
        y: 640,
        fontSize: 12,
        text: "quản lý các cấp",
        spans: [{ str: "quản lý các cấp", x: 255, y: 640, width: 95, height: 12 }],
      },
      {
        y: 600,
        fontSize: 12,
        text: "Thực hiện Công văn số 163/CAT-PX01 ngày 10/3/2023 của Công an tỉnh",
        spans: [
          {
            str: "Thực hiện Công văn số 163/CAT-PX01 ngày 10/3/2023 của Công an tỉnh",
            x: 90,
            y: 600,
            width: 440,
            height: 12,
          },
        ],
      },
      {
        y: 582,
        fontSize: 16, // taller OCR box on lowercase continuation must NOT become heading!
        text: "về việc tổng kết 10 năm thực hiện quy định số 164 ngày 01/02/2013 của Bộ",
        spans: [
          {
            str: "về việc tổng kết 10 năm thực hiện quy định số 164 ngày 01/02/2013 của Bộ",
            x: 60,
            y: 582,
            width: 470,
            height: 16,
          },
        ],
      },
      {
        y: 564,
        fontSize: 12,
        text: "Chính trị, phòng PA06 báo cáo kết quả thực hiện như sau:",
        spans: [
          {
            str: "Chính trị, phòng PA06 báo cáo kết quả thực hiện như sau:",
            x: 60,
            y: 564,
            width: 340,
            height: 12,
          },
        ],
      },
      {
        y: 315, // ~37% height from bottom (inside bottom 55% signature zone)
        fontSize: 11,
        text: "Nơi nhận: TRƯỞNG PHÒNG",
        spans: [
          { str: "Nơi nhận:", x: 60, y: 315, width: 65, height: 11 },
          { str: "TRƯỞNG PHÒNG", x: 360, y: 315, width: 130, height: 11 },
        ],
      },
      {
        y: 295,
        fontSize: 11,
        text: "- PX01; NH 8",
        spans: [
          { str: "- PX01;", x: 60, y: 295, width: 55, height: 11 },
          { str: "NH 8", x: 375, y: 295, width: 35, height: 11 },
        ],
      },
      {
        y: 275,
        fontSize: 11,
        text: "- Lưu: PA06.",
        spans: [{ str: "- Lưu: PA06.", x: 60, y: 275, width: 85, height: 11 }],
      },
      {
        y: 215,
        fontSize: 12,
        text: "Thượng tá Lê Hoàng Hưng",
        spans: [{ str: "Thượng tá Lê Hoàng Hưng", x: 345, y: 215, width: 160, height: 12 }],
      },
    ];

    const blocks = analyzePageLayout(lines, 595.28, 841.89, {
      isFirstPage: true,
      isLastPage: true,
    });

    // No false Heading blocks anywhere!
    expect(blocks.filter((b) => b.kind === "heading")).toHaveLength(0);

    // Multi-line subtitle merged cleanly
    const title = blocks.find((b) => b.kind === "doc-title");
    expect(title?.kind === "doc-title" && title.subtitle).toContain("quản lý các cấp");
    expect(title?.kind === "doc-title" && title.subtitle).toContain("Tổng kết 10 năm");

    // Signature block detected with red-stamp noise "NH 8" stripped
    const sig = blocks.find((b) => b.kind === "signature-two-col");
    expect(sig).toBeDefined();
    if (sig?.kind === "signature-two-col") {
      expect(sig.leftLines).toEqual(["Nơi nhận:", "- PX01;", "- Lưu: PA06."]);
      expect(sig.rightLines).toEqual(["TRƯỞNG PHÒNG", "Thượng tá Lê Hoàng Hưng"]);
    }
  });
});
