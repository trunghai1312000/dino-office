import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import {
  exportHtmlToDocxBytes,
  importDocxBytesToHtml,
} from "@/modules/docx/docxService";
import { importOoxmlDocxBytes } from "@/modules/docx/ooxmlImporter";

const TINY_PNG_BYTES = Uint8Array.from(
  Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
    "base64"
  )
);

async function buildMockDocx(parts: {
  documentXml: string;
  stylesXml?: string;
  settingsXml?: string;
  relsXml?: string;
  media?: Record<string, Uint8Array>;
}): Promise<Uint8Array> {
  const zip = new JSZip();
  zip.file("word/document.xml", parts.documentXml);
  if (parts.stylesXml) zip.file("word/styles.xml", parts.stylesXml);
  if (parts.settingsXml) zip.file("word/settings.xml", parts.settingsXml);
  if (parts.relsXml) zip.file("word/_rels/document.xml.rels", parts.relsXml);
  if (parts.media) {
    for (const [path, bytes] of Object.entries(parts.media)) {
      zip.file(path, bytes);
    }
  }
  return zip.generateAsync({ type: "uint8array" });
}

describe("ooxmlImporter comprehensive Word fidelity tests", () => {
  it("1. resolves styles.xml inheritance (docDefaults -> Normal -> basedOn) for firstLine indent, jc=both, explicit 0 override, and spacing", async () => {
    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:docDefaults>
          <w:rPrDefault>
            <w:rPr>
              <w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>
              <w:sz w:val="26"/>
            </w:rPr>
          </w:rPrDefault>
          <w:pPrDefault>
            <w:pPr>
              <w:spacing w:after="120" w:line="312" w:lineRule="auto"/>
            </w:pPr>
          </w:pPrDefault>
        </w:docDefaults>
        <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
          <w:name w:val="Normal"/>
          <w:pPr>
            <w:jc w:val="both"/>
            <w:ind w:firstLine="720"/>
          </w:pPr>
        </w:style>
        <w:style w:type="paragraph" w:styleId="BodyReport">
          <w:name w:val="Body Report"/>
          <w:basedOn w:val="Normal"/>
          <w:pPr>
            <w:spacing w:after="0" w:line="360" w:lineRule="auto"/>
          </w:pPr>
        </w:style>
        <w:style w:type="paragraph" w:styleId="NoIndent">
          <w:name w:val="No Indent"/>
          <w:basedOn w:val="BodyReport"/>
          <w:pPr>
            <w:ind w:firstLine="0"/>
            <w:spacing w:line="320" w:lineRule="exact"/>
          </w:pPr>
        </w:style>
      </w:styles>`;

    const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body>
          <w:p><w:r><w:t>Đoạn mặc định kế thừa Normal</w:t></w:r></w:p>
          <w:p><w:pPr><w:pStyle w:val="BodyReport"/></w:pPr><w:r><w:t>Đoạn BodyReport 1.5x</w:t></w:r></w:p>
          <w:p><w:pPr><w:pStyle w:val="NoIndent"/></w:pPr><w:r><w:t>Đoạn hủy thụt đầu dòng</w:t></w:r></w:p>
          <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701"/></w:sectPr>
        </w:body>
      </w:document>`;

    const bytes = await buildMockDocx({ documentXml, stylesXml });
    const res = await importOoxmlDocxBytes(bytes);

    // Default paragraph inherits Normal jc="both", firstLine=720 twips (36pt), docDefaults line=312 (1.3)
    expect(res.html).toContain(
      '<p style="text-align: justify; text-indent: 36pt; margin-bottom: 6pt; line-height: 1.3">Đoạn mặc định kế thừa Normal</p>'
    );
    // BodyReport inherits Normal jc/indent and overrides after=0 + line=1.5 (MUST NOT skip 1.5!)
    expect(res.html).toContain(
      '<p style="text-align: justify; text-indent: 36pt; margin-bottom: 0pt; line-height: 1.5">Đoạn BodyReport 1.5x</p>'
    );
    // NoIndent explicitly overrides firstLine="0" (no text-indent!) and exact line=320 twips (16pt)
    expect(res.html).toContain(
      '<p style="text-align: justify; margin-bottom: 0pt; line-height: 16pt">Đoạn hủy thụt đầu dòng</p>'
    );
  });

  it("2. parses <w:sectPr> pgSz (Letter) & pgMar twips to mm accurately without overwriting with 20/20/30/20", async () => {
    const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body>
          <w:p><w:r><w:t>Trang Letter</w:t></w:r></w:p>
          <w:sectPr>
            <w:pgSz w:w="12240" w:h="15840"/>
            <w:pgMar w:top="1440" w:right="1080" w:bottom="-1008" w:left="1440" w:header="720" w:footer="576"/>
          </w:sectPr>
        </w:body>
      </w:document>`;

    const bytes = await buildMockDocx({ documentXml });
    const res = await importOoxmlDocxBytes(bytes);

    expect(res.configPartial?.paperSize).toBe("Letter");
    expect(res.configPartial?.orientation).toBe("portrait");
    expect(res.margins).toEqual({
      top: 25.4,
      right: 19.1,
      bottom: 17.8,
      left: 25.4,
      header: 12.7,
      footer: 10.2,
    });
  });

  it("3. parses table with uneven gridCol (40%/60%), negative tblInd, TableGrid overridden by tcBorders=none, tblCellMar, vAlign, and vMerge", async () => {
    const stylesXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:style w:type="table" w:styleId="TableGrid">
          <w:tblPr>
            <w:tblBorders>
              <w:top w:val="single" w:sz="4" w:color="000000"/>
              <w:left w:val="single" w:sz="4" w:color="000000"/>
              <w:bottom w:val="single" w:sz="4" w:color="000000"/>
              <w:right w:val="single" w:sz="4" w:color="000000"/>
              <w:insideH w:val="single" w:sz="4" w:color="000000"/>
              <w:insideV w:val="single" w:sz="4" w:color="000000"/>
            </w:tblBorders>
          </w:tblPr>
        </w:style>
      </w:styles>`;

    const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body>
          <w:tbl>
            <w:tblPr>
              <w:tblStyle w:val="TableGrid"/>
              <w:tblW w:w="10000" w:type="dxa"/>
              <w:tblInd w:w="-450" w:type="dxa"/>
              <w:tblCellMar>
                <w:top w:w="0" w:type="dxa"/>
                <w:left w:w="60" w:type="dxa"/>
                <w:bottom w:w="0" w:type="dxa"/>
                <w:right w:w="60" w:type="dxa"/>
              </w:tblCellMar>
            </w:tblPr>
            <w:tblGrid>
              <w:gridCol w:w="4000"/>
              <w:gridCol w:w="6000"/>
            </w:tblGrid>
            <w:tr>
              <w:tc>
                <w:tcPr>
                  <w:vMerge w:val="restart"/>
                  <w:vAlign w:val="center"/>
                  <w:tcBorders>
                    <w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/>
                  </w:tcBorders>
                </w:tcPr>
                <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>ĐỘI 5</w:t></w:r></w:p>
              </w:tc>
              <w:tc>
                <w:tcPr>
                  <w:tcBorders>
                    <w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/>
                  </w:tcBorders>
                </w:tcPr>
                <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>CỘNG HOÀ XÃ HỘI CHỦ NGHĨA VIỆT NAM</w:t></w:r></w:p>
              </w:tc>
            </w:tr>
            <w:tr>
              <w:tc>
                <w:tcPr>
                  <w:vMerge/>
                  <w:tcBorders>
                    <w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/>
                  </w:tcBorders>
                </w:tcPr>
                <w:p/>
              </w:tc>
              <w:tc>
                <w:tcPr>
                  <w:tcBorders>
                    <w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/>
                  </w:tcBorders>
                </w:tcPr>
                <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>Độc lập – Tự do – Hạnh phúc</w:t></w:r></w:p>
              </w:tc>
            </w:tr>
          </w:tbl>
          <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="1701"/></w:sectPr>
        </w:body>
      </w:document>`;

    const bytes = await buildMockDocx({ documentXml, stylesXml });
    const res = await importOoxmlDocxBytes(bytes);

    expect(res.html).toContain('data-layout="borderless"');
    expect(res.html).toContain('data-table-indent-px="-30"');
    expect(res.html).toContain('data-table-width-px="667"');
    expect(res.html).toContain('data-cell-pad-v="0"');
    expect(res.html).toContain('data-cell-pad-h="4"');
    expect(res.html).toContain('colwidth="267"');
    expect(res.html).toContain('colwidth="400"');
    expect(res.html).toContain('width: 40%');
    expect(res.html).toContain('width: 60%');
    expect(res.html).toContain('rowspan="2"');
    expect(res.html).toContain("vertical-align: middle");
  });

  it("4. preserves consecutive spaces in <w:t xml:space='preserve'> on import and restores ASCII spaces on export", async () => {
    const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body>
          <w:p><w:r><w:t xml:space="preserve">TP. Hồ Chí Minh, ngày      tháng 06  năm 2026</w:t></w:r></w:p>
          <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="1701"/></w:sectPr>
        </w:body>
      </w:document>`;

    const bytes = await buildMockDocx({ documentXml });
    const imported = await importOoxmlDocxBytes(bytes);

    // 6 spaces -> " " + 5 "&nbsp;", 2 spaces -> " " + 1 "&nbsp;"
    expect(imported.html).toContain(
      "TP. Hồ Chí Minh, ngày &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;tháng 06 &nbsp;năm 2026"
    );

    // Export back to docx and confirm ASCII spaces exist in word/document.xml
    const exportedBytes = await exportHtmlToDocxBytes(imported.html, {
      margins: imported.margins,
    });
    const exportedZip = await JSZip.loadAsync(exportedBytes);
    const exportedXml = await exportedZip.file("word/document.xml")?.async("string");
    expect(exportedXml).toContain("ngày      tháng 06  năm 2026");
    expect(exportedXml).not.toContain("\u00a0");
  });

  it("5. parses <w:drawing> wp:extent EMU->px and hoists <mc:AlternateContent> horizontal divider line after </p>", async () => {
    const relsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rIdImg1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
      </Relationships>`;

    const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:document
        xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
        xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:v="urn:schemas-microsoft-com:vml">
        <w:body>
          <w:p>
            <w:pPr><w:jc w:val="center"/></w:pPr>
            <w:r><w:t>Độc lập – Tự do – Hạnh phúc</w:t></w:r>
            <w:r>
              <mc:AlternateContent>
                <mc:Choice Requires="wps">
                  <w:drawing>
                    <wp:inline>
                      <wp:extent cx="1524000" cy="0"/>
                      <a:graphic><a:graphicData><a:prstGeom prst="line"/><a:ln w="12700"><a:solidFill><a:srgbClr val="0F172A"/></a:solidFill></a:ln></a:graphicData></a:graphic>
                    </wp:inline>
                  </w:drawing>
                </mc:Choice>
                <mc:Fallback>
                  <w:pict><v:line from="0,0" to="120pt,0" strokecolor="#0F172A"/></w:pict>
                </mc:Fallback>
              </mc:AlternateContent>
            </w:r>
          </w:p>
          <w:p>
            <w:pPr><w:jc w:val="center"/></w:pPr>
            <w:r>
              <w:drawing>
                <wp:inline>
                  <wp:extent cx="4572000" cy="2743200"/>
                  <a:graphic><a:graphicData><a:blip r:embed="rIdImg1"/></a:graphicData></a:graphic>
                </wp:inline>
              </w:drawing>
            </w:r>
          </w:p>
          <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="1701"/></w:sectPr>
        </w:body>
      </w:document>`;

    const bytes = await buildMockDocx({
      documentXml,
      relsXml,
      media: { "word/media/image1.png": TINY_PNG_BYTES },
    });

    const imported = await importDocxBytesToHtml(bytes);

    // 1524000 EMU / 9525 = 160 px horizontal line hoisted AFTER </p>
    expect(imported.html).toContain("</p>\n<div data-docx-shape=\"true\"");
    expect(imported.html).toContain('data-width="160"');
    expect(imported.html).toContain('data-shape-type="line-short"');

    // 4572000 / 9525 = 480 px, 2743200 / 9525 = 288 px, centered
    expect(imported.html).toContain('data-width-px="480"');
    expect(imported.html).toContain('data-height-px="288"');
    expect(imported.html).toContain('data-align="center"');
    expect(imported.html).toContain("data:image/png;base64,");
  });

  it("6. round-trips negative (-200 dxa) and positive (+400 dxa) w:tblInd without clamping to 0 and preserves w:jc", async () => {
    const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:body>
          <w:tbl>
            <w:tblPr>
              <w:tblW w:w="9000" w:type="dxa"/>
              <w:tblInd w:w="-200" w:type="dxa"/>
            </w:tblPr>
            <w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="5000"/></w:tblGrid>
            <w:tr>
              <w:tc><w:p><w:r><w:t>Bảng âm</w:t></w:r></w:p></w:tc>
              <w:tc><w:p><w:r><w:t>Cột 2</w:t></w:r></w:p></w:tc>
            </w:tr>
          </w:tbl>
          <w:tbl>
            <w:tblPr>
              <w:tblW w:w="8000" w:type="dxa"/>
              <w:tblInd w:w="400" w:type="dxa"/>
            </w:tblPr>
            <w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="5000"/></w:tblGrid>
            <w:tr>
              <w:tc><w:p><w:r><w:t>Bảng dương</w:t></w:r></w:p></w:tc>
              <w:tc><w:p><w:r><w:t>Cột 2</w:t></w:r></w:p></w:tc>
            </w:tr>
          </w:tbl>
          <w:tbl>
            <w:tblPr>
              <w:tblW w:w="7000" w:type="dxa"/>
              <w:jc w:val="center"/>
            </w:tblPr>
            <w:tblGrid><w:gridCol w:w="3500"/><w:gridCol w:w="3500"/></w:tblGrid>
            <w:tr>
              <w:tc><w:p><w:r><w:t>Bảng giữa</w:t></w:r></w:p></w:tc>
              <w:tc><w:p><w:r><w:t>Cột 2</w:t></w:r></w:p></w:tc>
            </w:tr>
          </w:tbl>
          <w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701"/></w:sectPr>
        </w:body>
      </w:document>`;

    const bytes = await buildMockDocx({ documentXml });
    const imported = await importOoxmlDocxBytes(bytes);

    // -200 dxa / 15 = -13.3 px, +400 dxa / 15 = +26.7 px, center alignment preserved
    expect(imported.html).toContain('data-table-indent-px="-13.3"');
    expect(imported.html).toContain('data-table-indent-px="26.7"');
    expect(imported.html).toContain('data-table-align="center"');

    // Export back and re-import to verify negative & positive tblInd survive round-trip
    const exported = await exportHtmlToDocxBytes(imported.html, {
      margins: imported.margins,
    });
    const reimported = await importOoxmlDocxBytes(exported);
    expect(reimported.html).toContain('data-table-indent-px="-13.3"');
    expect(reimported.html).toContain('data-table-indent-px="26.7"');
    expect(reimported.html).toContain('data-table-align="center"');

    const exportedZip = await JSZip.loadAsync(exported);
    const exportedXml = await exportedZip.file("word/document.xml")?.async("string");
    expect(exportedXml).toMatch(/<w:tblInd[^>]*w:w="-199"/);
    expect(exportedXml).toMatch(/<w:tblInd[^>]*w:w="401"/);
  });

  it("7. keeps two tables completely independent when modifying table 1 tableIndentPx and colwidth", async () => {
    const html = `
      <table data-layout="borderless" data-table-indent-px="-30" data-table-width-px="600">
        <tbody>
          <tr>
            <td colwidth="240"><p>T1 C1</p></td>
            <td colwidth="360"><p>T1 C2</p></td>
          </tr>
        </tbody>
      </table>
      <p>Đoạn văn giữa hai bảng</p>
      <table data-table-indent-px="45" data-table-width-px="500">
        <tbody>
          <tr>
            <td colwidth="150"><p>T2 C1</p></td>
            <td colwidth="350"><p>T2 C2</p></td>
          </tr>
        </tbody>
      </table>
    `;

    const origMargins = { top: 20, bottom: 20, left: 30, right: 20 };
    const exported = await exportHtmlToDocxBytes(html, { margins: origMargins });
    const imported = await importOoxmlDocxBytes(exported);

    // Document margins untouched
    expect(imported.margins).toMatchObject(origMargins);

    // Table 1 and Table 2 keep independent indents & colwidths
    const tableMatches = [...imported.html.matchAll(/<table[^>]*>[\s\S]*?<\/table>/g)].map(
      (m) => m[0]
    );
    expect(tableMatches.length).toBe(2);
    expect(tableMatches[0]).toContain('data-table-indent-px="-30"');
    expect(tableMatches[0]).toContain('colwidth="240"');
    expect(tableMatches[0]).toContain('colwidth="360"');

    expect(tableMatches[1]).toContain('data-table-indent-px="45"');
    expect(tableMatches[1]).toContain('colwidth="150"');
    expect(tableMatches[1]).toContain('colwidth="350"');
  });
});
