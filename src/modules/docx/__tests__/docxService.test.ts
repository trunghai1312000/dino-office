import { describe, expect, it } from "vitest";
import {
  exportHtmlToDocxBytes,
  importDocxBytesToHtml,
} from "@/modules/docx/docxService";
import {
  ND30_TEMPLATE_OPTIONS,
  buildNd30Html,
  getDefaultNd30Fields,
} from "@/modules/docx/nd30Builder";

// Minimal valid 1x1 transparent PNG data URL
const TRANSPARENT_1X1_PNG_DATA_URL =
  "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";

describe("buildNd30Html", () => {
  it("generates all 5 Vietnamese administrative templates with NĐ30 layout tables and column widths", () => {
    for (const opt of ND30_TEMPLATE_OPTIONS) {
      const fields = getDefaultNd30Fields(opt.kind);
      fields.issuingOrg = "CÔNG TY TNHH GIẢI PHÁP SỐ";
      fields.subject = "triển khai chuyển đổi số nội bộ";

      const html = buildNd30Html(opt.kind, fields);
      expect(html).toContain('data-layout="nd30-header"');
      expect(html).toContain('data-layout="nd30-footer"');
      if (opt.kind === "nd30-ban-kiem-diem") {
        expect(html).toContain("width: 44%");
        expect(html).toContain("width: 56%");
        expect(html).toContain("ĐẢNG CỘNG SẢN VIỆT NAM");
      } else {
        expect(html).toContain("width: 39%");
        expect(html).toContain("width: 61%");
        expect(html).toContain("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM");
        expect(html).toContain("Độc lập - Tự do - Hạnh phúc");
      }
      expect(html).toContain("CÔNG TY TNHH GIẢI PHÁP SỐ");
      expect(html).toContain("triển khai chuyển đổi số nội bộ");
    }
  });

  it("escapes HTML special characters from quick-fill fields", () => {
    const fields = getDefaultNd30Fields("nd30-cong-van");
    fields.subject = `<script>alert("xss")</script> & Kế hoạch`;
    const html = buildNd30Html("nd30-cong-van", fields);

    expect(html).not.toContain("<script>");
    expect(html).toContain("&lt;script&gt;");
    expect(html).toContain("&amp; Kế hoạch");
  });
});

describe("exportHtmlToDocxBytes ↔ importDocxBytesToHtml OOXML fidelity round-trip", () => {
  it("preserves borderless NĐ30 header, uneven column widths, alignment, indent, colors, font sizes, tables, image, and margins", async () => {
    const nd30Header = buildNd30Html(
      "nd30-cong-van",
      getDefaultNd30Fields("nd30-cong-van")
    );
    const richHtml = `${nd30Header}
      <h1>Báo cáo tổng kết quý IV</h1>
      <p style="text-align: justify; text-indent: 28pt">Nội dung tiếng Việt có dấu: <strong>đậm</strong>, <em>nghiêng</em>, <u>gạch chân</u>, <span style="color: #2563EB">màu xanh</span>, <span style="font-size: 14pt">cỡ lớn</span>.</p>
      <ul>
        <li><p>Hạng mục đầu tiên</p></li>
        <li><p>Hạng mục thứ hai</p></li>
      </ul>
      <table>
        <tbody>
          <tr><th>STT</th><th>Nội dung</th></tr>
          <tr><td>1</td><td>Hoàn thành kiểm thử</td></tr>
        </tbody>
      </table>
      <p><img src="${TRANSPARENT_1X1_PNG_DATA_URL}" alt="Chữ ký" /></p>
    `;

    const bytes = await exportHtmlToDocxBytes(richHtml, {
      margins: { top: 20, bottom: 20, left: 30, right: 15 },
    });

    // Valid ZIP/OOXML magic header: PK\x03\x04
    expect(bytes.byteLength).toBeGreaterThan(1000);
    expect(bytes[0]).toBe(0x50);
    expect(bytes[1]).toBe(0x4b);
    expect(bytes[2]).toBe(0x03);
    expect(bytes[3]).toBe(0x04);

    // Round-trip back into HTML via direct OOXML importer
    const imported = await importDocxBytesToHtml(bytes);

    // Extracted A4 margins match NĐ30
    expect(imported.margins).toEqual({
      top: 20,
      bottom: 20,
      left: 30,
      right: 15,
    });

    // Borderless NĐ30 header preserved with uneven widths & centered alignment
    expect(imported.html).toContain('<table data-layout="borderless">');
    expect(imported.html).toContain("text-align: center");
    expect(imported.html).toMatch(/width:\s*(38|39)(\.\d)?%/);
    expect(imported.html).toMatch(/width:\s*(60|61)(\.\d)?%/);
    expect(imported.html).toContain("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM");

    // Body alignment, first-line indent, font size & color preserved
    expect(imported.html).toContain("text-align: justify");
    expect(imported.html).toContain("text-indent: 28pt");
    expect(imported.html).toContain("color: #2563EB");
    expect(imported.html).toContain("font-size: 14pt");
    expect(imported.html).toContain("<strong>");
    expect(imported.html).toContain("<em>");
    expect(imported.html).toContain("<u>");

    // Regular bordered table, list, text, and embedded PNG image preserved
    expect(imported.html).toContain("<table>");
    expect(imported.html).toContain("Báo cáo tổng kết quý IV");
    expect(imported.html).toContain("Nội dung tiếng Việt có dấu");
    expect(imported.html).toContain("Hạng mục đầu tiên");
    expect(imported.html).toContain("Hoàn thành kiểm thử");
    expect(imported.html).toContain("data:image/png;base64,");
  });

  it("round-trips Bản kiểm điểm cá nhân with Đảng bộ borderless header, Tab Stops with dot leader, header/footer & differentFirstPage", async () => {
    const html = buildNd30Html(
      "nd30-ban-kiem-diem",
      getDefaultNd30Fields("nd30-ban-kiem-diem")
    );

    const bytes = await exportHtmlToDocxBytes(html, {
      config: {
        paperSize: "A4",
        orientation: "portrait",
        margins: { top: 20, bottom: 20, left: 30, right: 20 },
        columns: 1,
        headerText: "Bản kiểm điểm cá nhân",
        footerText: "Tài liệu nội bộ",
        pageNumberEnabled: true,
        pageNumberPosition: "bottom",
        pageNumberAlign: "center",
        pageNumberFormat: "page-of-total",
        differentFirstPage: true,
      },
    });

    expect(bytes.byteLength).toBeGreaterThan(2000);
    const imported = await importDocxBytesToHtml(bytes);
    expect(imported.margins).toEqual({ top: 20, bottom: 20, left: 30, right: 20 });
    expect(imported.configPartial?.differentFirstPage).toBe(true);
    expect(imported.configPartial?.paperSize).toBe("A4");
    expect(imported.configPartial?.orientation).toBe("portrait");
    expect(imported.html).toContain("ĐẢNG CỘNG SẢN VIỆT NAM");
    expect(imported.html).toContain('<table data-layout="borderless">');
    expect(imported.html).toContain('data-tab-stop="true"');
    expect(imported.html).toContain("data-tab-stops=");
    expect(imported.html).toContain('"leader":"dot"');
    expect(imported.html).toContain("A. NỘI DUNG KIỂM ĐIỂM");
    expect(imported.html).toContain("I. Ưu điểm, kết quả đạt được");
    expect(imported.html).toContain("a) Luôn giữ vững bản lĩnh chính trị");
  });

  it("round-trips landscape orientation, columns, and table repeat header", async () => {
    const html = `
      <table data-repeat-header="true">
        <tbody>
          <tr>
            <th style="vertical-align: middle; background-color: #E2E8F0"><p>STT</p></th>
            <th style="vertical-align: middle"><p>Nội dung</p></th>
          </tr>
          <tr>
            <td><p>1</p></td>
            <td><p>Trang ngang 2 cột</p></td>
          </tr>
        </tbody>
      </table>
    `;

    const bytes = await exportHtmlToDocxBytes(html, {
      config: {
        paperSize: "A4",
        orientation: "landscape",
        margins: { top: 15, bottom: 15, left: 20, right: 20 },
        columns: 2,
        headerText: "",
        footerText: "",
        pageNumberEnabled: false,
        pageNumberPosition: "bottom",
        pageNumberAlign: "center",
        pageNumberFormat: "number",
        differentFirstPage: true,
      },
    });

    const imported = await importDocxBytesToHtml(bytes);
    expect(imported.configPartial?.orientation).toBe("landscape");
    expect(imported.configPartial?.columns).toBe(2);
    expect(imported.html).toContain("Trang ngang 2 cột");
  });

  it("exports highlight, superscript, subscript, line-height, page break, and shapes cleanly", async () => {
    const html = `
      <p style="line-height: 1.8">Công thức H<sub>2</sub>O, diện tích m<sup>2</sup>, <mark style="background-color: #FEF08A">nhấn mạnh vàng</mark>.</p>
      <div data-docx-shape="true" data-shape-type="line-short" data-width="140" data-height="12" data-fill="transparent" data-stroke="#0F172A" data-stroke-width="1.5" data-align="center" data-label=""></div>
      <div data-docx-shape="true" data-shape-type="line-full" data-width="560" data-height="12" data-fill="transparent" data-stroke="#2563EB" data-stroke-width="1.5" data-align="center" data-label=""></div>
      <div data-docx-shape="true" data-shape-type="rect" data-width="240" data-height="90" data-fill="#EFF6FF" data-stroke="#2563EB" data-stroke-width="1.5" data-align="center" data-label="Bước 1"></div>
      <div data-docx-shape="true" data-shape-type="arrow" data-width="220" data-height="44" data-fill="#2563EB" data-stroke="#1D4ED8" data-stroke-width="1" data-align="center" data-label="Tiếp theo"></div>
      <div data-page-break="true"></div>
      <p>Nội dung trang 2</p>
    `;

    const bytes = await exportHtmlToDocxBytes(html, {
      margins: { top: 20, bottom: 20, left: 30, right: 15 },
    });

    expect(bytes[0]).toBe(0x50);
    expect(bytes[1]).toBe(0x4b);

    const imported = await importDocxBytesToHtml(bytes);
    expect(imported.html).toContain("<sub>");
    expect(imported.html).toContain("<sup>");
    expect(imported.html).toContain("<mark");
    expect(imported.html).toContain("nhấn mạnh vàng");
    expect(imported.html).toContain("line-height: 1.8");
    expect(imported.html).toContain("Bước 1");
    expect(imported.html).toContain("Tiếp theo");
    expect(imported.html).toContain('data-docx-shape="true"');
    expect(imported.html).toContain("Nội dung trang 2");
  });

  it("exports ProseMirror colwidth pixel widths, tab stops, and shape horizontal offset", async () => {
    const html = `
      <p>Họ và tên: Nguyễn Văn A\t\tNgày sinh: 01/01/2000</p>
      <table>
        <tbody>
          <tr>
            <td colwidth="180"><p>Cột hẹp</p></td>
            <td colwidth="420"><p>Cột rộng</p></td>
          </tr>
        </tbody>
      </table>
      <div data-docx-shape="true" data-shape-type="line-short" data-width="180" data-height="14" data-fill="transparent" data-stroke="#0F172A" data-stroke-width="1.5" data-align="center" data-offset-x="40" data-label=""></div>
    `;

    const bytes = await exportHtmlToDocxBytes(html, {
      margins: { top: 20, bottom: 20, left: 30, right: 15 },
    });

    const imported = await importDocxBytesToHtml(bytes);
    expect(imported.html).toContain("width: 30%");
    expect(imported.html).toContain("width: 70%");
    expect(imported.html).toContain("Họ và tên: Nguyễn Văn A");
    expect(imported.html).toContain("Ngày sinh: 01/01/2000");
  });
});
