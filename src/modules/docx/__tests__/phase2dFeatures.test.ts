import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { parseDocx } from "@/engines/docx-engine";
import {
  deleteParsedDocForTab,
  exportDocxWithBytePreservingPatch,
  importDocxWithGenOfficeEngine,
} from "@/modules/docx/docxEngineBridge";
import { exportHtmlToDocxBytes } from "@/modules/docx/docxService";
import {
  buildBatchMergedZipBytes,
  buildCombinedMergedHtml,
  mergeDataFromRows,
  parseCsvTextToRows,
  substituteMergeFieldsInHtml,
} from "@/modules/docx/features/mailMergeEngine";
import { DEFAULT_DOCX_CONFIG } from "@/modules/docx/types";
import { DEFAULT_SHAPE_ATTRS } from "@/modules/docx/ShapeNodeView";
import { resolveDrawRect } from "@/modules/docx/features/ShapeDrawOverlay";

describe("Phase 2D — Mail Merge Engine", () => {
  it("parses CSV with UTF-8 BOM, semicolon delimiter, quotes, and Vietnamese text", () => {
    const csv = `\uFEFFHoTen;ChucVu;GhiChu\r\n"Nguyễn Văn An";Trưởng phòng;"Họp, sáng thứ 2"\r\nTrần Thị Bình;Chuyên viên;Bình thường\r\n`;
    const rows = parseCsvTextToRows(csv);
    expect(rows.length).toBe(3);
    expect(rows[1]).toEqual(["Nguyễn Văn An", "Trưởng phòng", "Họp, sáng thứ 2"]);

    const data = mergeDataFromRows(rows);
    expect(data.fields).toEqual(["HoTen", "ChucVu", "GhiChu"]);
    expect(data.records.length).toBe(2);
  });

  it("substitutes both merge-field nodes and raw «Field» tokens safely", () => {
    const html = `<p>Kính gửi <span data-merge-field="HoTen" class="vn-merge-field">«HoTen»</span>, chức vụ «ChucVu».</p>`;
    const out = substituteMergeFieldsInHtml(html, {
      HoTen: "Nguyễn <Hải>",
      ChucVu: "Kỹ sư",
    });
    expect(out).toContain("Nguyễn &lt;Hải&gt;");
    expect(out).toContain("Kỹ sư");
    expect(out).not.toContain("«HoTen»");

    const combined = buildCombinedMergedHtml(html, {
      fields: ["HoTen", "ChucVu"],
      records: [
        { HoTen: "A", ChucVu: "TP" },
        { HoTen: "B", ChucVu: "CV" },
      ],
    });
    expect(combined).toContain('data-page-break="true"');
  });

  it("packs batch-merged .docx files into a downloadable ZIP with safe filenames", async () => {
    const data = {
      fields: ["HoTen"],
      records: [{ HoTen: "Nguyen Van A" }, { HoTen: "Nguyen Van A" }],
    };
    const zipBytes = await buildBatchMergedZipBytes(
      "<p>Xin chào «HoTen»</p>",
      data,
      "GiayMoi_{HoTen}",
      (html) => exportHtmlToDocxBytes(html)
    );
    const zip = await JSZip.loadAsync(zipBytes);
    const names = Object.keys(zip.files).sort();
    expect(names).toEqual([
      "GiayMoi_Nguyen Van A.docx",
      "GiayMoi_Nguyen Van A_2.docx",
    ]);
  });
});

describe("Phase 2D — Byte-Preserving Table Cell-Patch & New Table Generation", () => {
  it("patches a single edited cell and inserts a brand-new table via docx-engine", async () => {
    const tabId = "phase2d-patch-test";
    const origHtml = `
      <p>Đoạn mở đầu giữ nguyên.</p>
      <table>
        <tbody>
          <tr><td><p>Ô A1</p></td><td><p>Ô B1</p></td></tr>
          <tr><td><p>Ô A2</p></td><td><p>Ô B2</p></td></tr>
        </tbody>
      </table>
    `;
    const origBytes = await exportHtmlToDocxBytes(origHtml);
    const imported = await importDocxWithGenOfficeEngine(origBytes, tabId);

    // Edit only one cell ("Ô B2" -> "Ô B2 ĐÃ SỬA") and append a new 2x1 table
    const editedHtml =
      imported.html.replace("Ô B2", "Ô B2 ĐÃ SỬA") +
      `<table><tbody><tr><td><p>Bảng mới C1</p></td></tr><tr><td><p>Bảng mới C2</p></td></tr></tbody></table>`;

    const savedBytes = await exportDocxWithBytePreservingPatch(
      tabId,
      editedHtml,
      { config: DEFAULT_DOCX_CONFIG },
      () => {
        throw new Error("Should not hit fallbackExporter for cell-patch or new table!");
      }
    );

    const reopened = await parseDocx(savedBytes);
    const tables = reopened.blocks.filter((b) => b.type === "table");
    expect(tables.length).toBe(2);
    const firstTableText = JSON.stringify(tables[0]!.table!.rows);
    expect(firstTableText).toContain("Ô A1");
    expect(firstTableText).toContain("Ô B2 ĐÃ SỬA");
    const secondTableText = JSON.stringify(tables[1]!.table!.rows);
    expect(secondTableText).toContain("Bảng mới C1");

    deleteParsedDocForTab(tabId);
  });
});

describe("Phase 2D — Header / Footer Variants (First / Odd / Even)", () => {
  it("round-trips First, Default (Odd), and Even headers via saveDocx", async () => {
    const tabId = "phase2d-hf-test";
    const origBytes = await exportHtmlToDocxBytes("<p>Nội dung văn bản nhiều trang.</p>");
    const imported = await importDocxWithGenOfficeEngine(origBytes, tabId);

    const cfg = {
      ...DEFAULT_DOCX_CONFIG,
      differentFirstPage: true,
      differentOddEven: true,
      headerText: "Tiêu đề trang lẻ",
      headerFirstText: "Tiêu đề trang đầu",
      headerEvenText: "Tiêu đề trang chẵn",
      footerText: "Chân trang mặc định",
      pageNumberEnabled: true,
      pageNumberPosition: "bottom" as const,
    };

    const savedBytes = await exportDocxWithBytePreservingPatch(
      tabId,
      imported.html,
      { config: cfg, headerFooterDirty: true },
      exportHtmlToDocxBytes
    );

    const reopened = await importDocxWithGenOfficeEngine(savedBytes);
    expect(reopened.configPartial.differentFirstPage).toBe(true);
    expect(reopened.configPartial.differentOddEven).toBe(true);
    expect(reopened.configPartial.headerText).toContain("Tiêu đề trang lẻ");
    expect(reopened.configPartial.headerFirstText).toContain("Tiêu đề trang đầu");
    expect(reopened.configPartial.headerEvenText).toContain("Tiêu đề trang chẵn");

    deleteParsedDocForTab(tabId);
  });
});

describe("Floating 2D Shapes & Draw-on-Page (GenOffice parity)", () => {
  it("defaults floating shapes with offsetY, rotation, wrapMode, and strokeDash", () => {
    expect(DEFAULT_SHAPE_ATTRS["line-short"].wrapMode).toBe("front");
    expect(DEFAULT_SHAPE_ATTRS["line-short"].offsetY).toBe(0);
    expect(DEFAULT_SHAPE_ATTRS["line-short"].rotation).toBe(0);
    expect(DEFAULT_SHAPE_ATTRS["line-short"].strokeDash).toBe("solid");
    expect(DEFAULT_SHAPE_ATTRS["line-full"].wrapMode).toBe("block");
  });

  it("resolves drag-to-draw rects accurately with and without Shift lock", () => {
    expect(resolveDrawRect(100, 100, 220, 160, false)).toEqual({
      x: 100,
      y: 100,
      w: 120,
      h: 60,
    });
    expect(resolveDrawRect(100, 100, 220, 160, true)).toEqual({
      x: 100,
      y: 100,
      w: 120,
      h: 120,
    });
    expect(resolveDrawRect(200, 200, 140, 120, true)).toEqual({
      x: 120,
      y: 120,
      w: 80,
      h: 80,
    });
  });
});
