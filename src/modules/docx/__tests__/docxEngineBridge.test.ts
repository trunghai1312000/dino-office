import fs from "node:fs";
import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import { parseDocx } from "@/engines/docx-engine";
import {
  deleteParsedDocForTab,
  exportDocxWithBytePreservingPatch,
  importDocxWithGenOfficeEngine,
} from "@/modules/docx/docxEngineBridge";

async function buildSampleDocx(): Promise<Uint8Array> {
  const zip = new JSZip();

  zip.file(
    "[Content_Types].xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
</Types>`
  );

  zip.file(
    "_rels/.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
</Relationships>`
  );

  zip.file(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`
  );

  zip.file(
    "docProps/core.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title>Báo cáo mẫu kiểm thử</dc:title>
  <dc:creator>Nguyễn Trung Hải</dc:creator>
</cp:coreProperties>`
  );

  zip.file(
    "word/styles.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
    <w:name w:val="Normal"/>
    <w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:sz w:val="26"/></w:rPr>
  </w:style>
  <w:style w:type="paragraph" w:styleId="Heading1">
    <w:name w:val="heading 1"/>
    <w:basedOn w:val="Normal"/>
    <w:pPr><w:outlineLvl w:val="0"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="32"/></w:rPr>
  </w:style>
</w:styles>`
  );

  zip.file(
    "word/document.xml",
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:tbl>
      <w:tblPr>
        <w:tblW w:w="9600" w:type="dxa"/>
        <w:tblInd w:w="-200" w:type="dxa"/>
        <w:tblBorders>
          <w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>
          <w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>
        </w:tblBorders>
      </w:tblPr>
      <w:tblGrid>
        <w:gridCol w:w="4000"/>
        <w:gridCol w:w="5600"/>
      </w:tblGrid>
      <w:tr>
        <w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>ĐƠN VỊ 1</w:t></w:r></w:p></w:tc>
        <w:tc><w:tcPr><w:tcW w:w="5600" w:type="dxa"/></w:tcPr><w:p><w:r><w:t xml:space="preserve">Ngày      tháng 06 năm 2026</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p>
      <w:pPr><w:pStyle w:val="Heading1"/><w:jc w:val="center"/></w:pPr>
      <w:r><w:t>TIÊU ĐỀ BÁO CÁO</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:jc w:val="both"/><w:ind w:firstLine="720"/></w:pPr>
      <w:r><w:t>Đoạn văn thứ nhất có thể sửa đổi.</w:t></w:r>
    </w:p>
    <w:p>
      <w:pPr><w:jc w:val="both"/></w:pPr>
      <w:r><w:t>Đoạn văn thứ hai giữ nguyên byte gốc.</w:t></w:r>
    </w:p>
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="1701"/>
    </w:sectPr>
  </w:body>
</w:document>`
  );

  return zip.generateAsync({ type: "uint8array" });
}

describe("GenOffice docx-engine bridge", () => {
  it("parses margins, borderless table with negative tblInd, consecutive spaces, and docxIndex anchors", async () => {
    const tabId = "test-import-tab";
    try {
      const bytes = await buildSampleDocx();
      const result = await importDocxWithGenOfficeEngine(bytes, tabId);

      expect(result.engineLabel).toBe("GenOffice docx-engine");
      expect(result.properties.core.title).toBe("Báo cáo mẫu kiểm thử");
      expect(result.properties.core.creator).toBe("Nguyễn Trung Hải");
      expect(result.configPartial.paperSize).toBe("A4");
      expect(result.margins.top).toBeCloseTo(20, 0);
      expect(result.margins.left).toBeCloseTo(30, 0);
      expect(result.margins.right).toBeCloseTo(15, 0);

      expect(result.html).toContain('data-layout="borderless"');
      expect(result.html).toContain('data-table-indent-px="-13"');
      expect(result.html).toContain("data-docx-index=");
      expect(result.html).toContain("text-align: justify");
      expect(result.html).toContain("\u00A0");
    } finally {
      deleteParsedDocForTab(tabId);
    }
  });

  it("patch-saves only edited paragraph while preserving untouched paragraph and borderless table", async () => {
    const tabId = "test-roundtrip-tab";
    try {
      const originalBytes = await buildSampleDocx();
      const imported = await importDocxWithGenOfficeEngine(originalBytes, tabId);

      const editedHtml = imported.html.replace(
        "Đoạn văn thứ nhất có thể sửa đổi.",
        "Đoạn văn thứ nhất ĐÃ CẬP NHẬT qua patch."
      );
      expect(editedHtml).not.toBe(imported.html);

      let fallbackCalled = false;
      const savedBytes = await exportDocxWithBytePreservingPatch(
        tabId,
        editedHtml,
        { margins: imported.margins },
        async () => {
          fallbackCalled = true;
          return new Uint8Array();
        }
      );

      expect(fallbackCalled).toBe(false);
      expect(savedBytes.byteLength).toBeGreaterThan(200);

      const reparsed = await parseDocx(savedBytes);
      const allTexts = reparsed.blocks
        .map((b) =>
          b.type === "table" && b.table
            ? b.table.rows
                .flat()
                .map((c) => c.paras.join(" "))
                .join(" ")
            : (b.runs ?? []).map((r) => r.text).join("")
        )
        .join("\n");

      expect(allTexts).toContain("Đoạn văn thứ nhất ĐÃ CẬP NHẬT qua patch.");
      expect(allTexts).toContain("Đoạn văn thứ hai giữ nguyên byte gốc.");
      expect(allTexts).toContain("ĐƠN VỊ 1");
    } finally {
      deleteParsedDocForTab(tabId);
    }
  });

  it("smoke-tests real bao_cao_tien_do.docx when present", async () => {
    const samplePath =
      "C:/Users/Acer/.gemini/antigravity/brain/d0755abf-3a75-4609-aaeb-734bdeb4d56e/.user_uploaded/media_1797764755590_df76e5f3.docx";
    if (!fs.existsSync(samplePath)) return;

    const tabId = "test-real-docx";
    try {
      const bytes = new Uint8Array(fs.readFileSync(samplePath));
      const res = await importDocxWithGenOfficeEngine(bytes, tabId);
      expect(res.html.length).toBeGreaterThan(500);
      expect(res.html).toContain("<table");
      expect(res.margins.left).toBeGreaterThan(0);
    } finally {
      deleteParsedDocForTab(tabId);
    }
  });
});
