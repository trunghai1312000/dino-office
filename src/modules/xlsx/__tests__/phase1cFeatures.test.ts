import JSZip from "jszip";
import { describe, expect, it } from "vitest";
import type { IWorkbookData } from "@univerjs/core";
import {
  parseChartData,
  recommendCharts,
} from "@/modules/xlsx/features/chartEngine";
import { computePivotTable } from "@/modules/xlsx/features/pivotEngine";
import {
  addThreadReply,
  createThread,
  deleteThreadItem,
  editThreadText,
  filterThreads,
  toggleThreadResolved,
} from "@/modules/xlsx/features/threadedComments";
import {
  patchWorksheetXml,
  patchXlsxBytesPreservingStyles,
} from "@/modules/xlsx/features/xlsxPatchSaver";

describe("Phase 1C — Byte-Preserving XLSX Patch Saver", () => {
  it("patches <sheetData> while preserving style index and untouched XML parts", () => {
    const originalXml =
      '<?xml version="1.0" encoding="UTF-8"?>' +
      '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
      '<cols><col min="1" max="1" width="20"/></cols>' +
      '<sheetData>' +
      '<row r="1"><c r="A1" s="3"><v>100</v></c></row>' +
      '</sheetData>' +
      '<mergeCells count="1"><mergeCell ref="B1:C1"/></mergeCells>' +
      '</worksheet>';

    const patched = patchWorksheetXml(originalXml, [
      { row: 0, col: 0, value: 250 },
      { row: 1, col: 1, formula: "=A1*2", value: 500 },
      { row: 2, col: 0, value: "Tiếng Việt & <Test>" },
    ]);

    expect(patched).toContain('<c r="A1" s="3"><v>250</v></c>');
    expect(patched).toContain('<c r="B2"><f>A1*2</f><v>500</v></c>');
    expect(patched).toContain('t="inlineStr"');
    expect(patched).toContain("Tiếng Việt &amp; &lt;Test&gt;");
    expect(patched).toContain('<cols><col min="1" max="1" width="20"/></cols>');
    expect(patched).toContain('<mergeCells count="1"><mergeCell ref="B1:C1"/></mergeCells>');
  });

  it("handles self-closing <sheetData/> cleanly", () => {
    const emptyXml = '<worksheet><sheetData/></worksheet>';
    const patched = patchWorksheetXml(emptyXml, [{ row: 0, col: 0, value: 42 }]);
    expect(patched).toBe('<worksheet><sheetData><row r="1"><c r="A1"><v>42</v></c></row></sheetData></worksheet>');
  });

  it("keeps styles, charts, and pivotTables byte-identical inside a real ZIP archive", async () => {
    const stylesBytes = "<styleSheet><fonts count=\"1\"/></styleSheet>";
    const chartBytes = "<c:chartSpace><c:title>Original Chart</c:title></c:chartSpace>";
    const pivotBytes = "<pivotTableDefinition name=\"Pivot1\"/>";

    const zip = new JSZip();
    zip.file(
      "xl/workbook.xml",
      '<workbook><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'
    );
    zip.file(
      "xl/_rels/workbook.xml.rels",
      '<Relationships><Relationship Id="rId1" Target="worksheets/sheet1.xml"/></Relationships>'
    );
    zip.file(
      "xl/worksheets/sheet1.xml",
      '<worksheet><sheetData><row r="1"><c r="A1" s="7"><v>10</v></c></row></sheetData></worksheet>'
    );
    zip.file("xl/styles.xml", stylesBytes);
    zip.file("xl/charts/chart1.xml", chartBytes);
    zip.file("xl/pivotTables/pivotTable1.xml", pivotBytes);

    const origBytes = await zip.generateAsync({ type: "uint8array" });

    const initialSnap: Partial<IWorkbookData> = {
      sheetOrder: ["s1"],
      sheets: {
        s1: {
          id: "s1",
          name: "Sheet1",
          cellData: { 0: { 0: { v: 10 } } },
        },
      },
    };
    const currentSnap: Partial<IWorkbookData> = {
      sheetOrder: ["s1"],
      sheets: {
        s1: {
          id: "s1",
          name: "Sheet1",
          cellData: { 0: { 0: { v: 99 } }, 1: { 0: { f: "=A1+1", v: 100 } } },
        },
      },
    };

    const result = await patchXlsxBytesPreservingStyles(origBytes, initialSnap, currentSnap);
    expect(result.mode).toBe("patched");
    expect(result.patchedCells).toBe(2);

    const savedZip = await JSZip.loadAsync(result.bytes);
    expect(await savedZip.file("xl/styles.xml")!.async("string")).toBe(stylesBytes);
    expect(await savedZip.file("xl/charts/chart1.xml")!.async("string")).toBe(chartBytes);
    expect(await savedZip.file("xl/pivotTables/pivotTable1.xml")!.async("string")).toBe(pivotBytes);
    const savedSheet = await savedZip.file("xl/worksheets/sheet1.xml")!.async("string");
    expect(savedSheet).toContain('<c r="A1" s="7"><v>99</v></c>');
    expect(savedSheet).toContain('<c r="A2"><f>A1+1</f><v>100</v></c>');
  });
});

describe("Phase 1C — Chart Engine & Recommendations", () => {
  it("parses categories/series and recommends line chart for time series", () => {
    const grid = [
      ["Tháng", "Doanh thu"],
      ["Tháng 1", 100],
      ["Tháng 2", 140],
      ["Tháng 3", 180],
    ];
    const parsed = parseChartData(grid);
    expect(parsed?.categories).toEqual(["Tháng 1", "Tháng 2", "Tháng 3"]);
    expect(parsed?.series[0]?.values).toEqual([100, 140, 180]);

    const rec = recommendCharts(grid);
    expect(rec?.items[0]?.kind).toBe("line");
    expect(rec?.items.some((i) => i.kind === "pie")).toBe(true);
  });

  it("recommends scatter for numeric x/y pairs and combo for mixed scales", () => {
    const xy = [
      ["X", "Y"],
      [1, 2],
      [2, 5],
      [3, 7],
      [4, 10],
      [5, 13],
    ];
    expect(recommendCharts(xy)?.items[0]?.kind).toBe("scatter");

    const mixed = [
      ["Quý", "Doanh thu", "Tỷ lệ"],
      ["Q1", 10000, 0.2],
      ["Q2", 15000, 0.3],
      ["Q3", 12000, 0.25],
    ];
    expect(recommendCharts(mixed)?.items.some((i) => i.kind === "combo")).toBe(true);
  });
});

describe("Phase 1C — Pivot Table Engine", () => {
  it("groups, cross-tabs, filters, and calculates row/column totals", () => {
    const data = [
      ["Vùng", "Quý", "DoanhThu"],
      ["Bắc", "Q1", 100],
      ["Bắc", "Q2", 200],
      ["Nam", "Q1", 150],
      ["Trung", "Q1", 50],
    ];

    const table = computePivotTable(data, {
      rowFields: [0],
      colFields: [1],
      valueFields: [{ colIndex: 2, label: "DoanhThu", agg: "sum" }],
      filters: [{ colIndex: 0, excluded: ["Trung"] }],
      showRowTotals: true,
      showColTotals: true,
    });

    expect(table.headers).toEqual([
      "Vùng",
      "Q1 — DoanhThu (SUM)",
      "Q2 — DoanhThu (SUM)",
      "Tổng DoanhThu",
    ]);
    expect(table.rows).toHaveLength(3); // Bắc, Nam, Tổng cộng
    expect(table.rows[0]?.cells).toEqual(["Bắc", 100, 200, 300]);
    expect(table.rows[1]?.cells).toEqual(["Nam", 150, 0, 150]);
    expect(table.rows[2]).toEqual({ cells: ["Tổng cộng", 250, 200, 450], isTotal: true });
  });
});

describe("Phase 1C — Threaded Comments", () => {
  it("supports create, reply, edit, resolve, delete, and filtering", () => {
    let list = [createThread("s1", "b2", "Kiểm tra số liệu", "Hải")];
    const tid = list[0]!.id;

    list = addThreadReply(list, tid, "Đã đối chiếu", "Lan");
    expect(list[0]?.replies).toHaveLength(1);

    list = editThreadText(list, tid, "Đã kiểm tra xong");
    expect(list[0]?.text).toBe("Đã kiểm tra xong");

    list = toggleThreadResolved(list, tid);
    expect(filterThreads(list, "s1", "open")).toHaveLength(0);
    expect(filterThreads(list, "s1", "resolved")).toHaveLength(1);

    const rid = list[0]!.replies[0]!.id;
    list = deleteThreadItem(list, tid, rid);
    expect(list[0]?.replies).toHaveLength(0);

    list = deleteThreadItem(list, tid);
    expect(list).toHaveLength(0);
  });
});
