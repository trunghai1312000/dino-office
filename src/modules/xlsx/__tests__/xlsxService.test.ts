import { describe, expect, it } from "vitest";
import {
  BooleanNumber,
  BorderStyleTypes,
  CellValueType,
  HorizontalAlign,
  LocaleType,
  VerticalAlign,
  WrapStrategy,
} from "@univerjs/core";
import {
  createStarterUniverWorkbook,
  exportUniverDataToXlsxBytes,
  exportUniverSheetToCsv,
  importXlsxBytesToUniverData,
} from "@/modules/xlsx/univerBridge";
import {
  rustWorkbookToUniverData,
  type RustRangeResult,
  type RustWorkbookMetadata,
} from "@/modules/xlsx/xlsxRustClient";

describe("Univer spreadsheet bridge & Rust client", () => {
  it("builds starter xlsx-du-toan workbook with 2 sheets, merges, styles, and formulas", () => {
    const wb = createStarterUniverWorkbook("xlsx-du-toan", "test-wb");
    expect(wb.locale).toBe(LocaleType.VI_VN);
    expect(wb.sheetOrder).toHaveLength(2);

    const mainSheet = wb.sheets?.[wb.sheetOrder![0]];
    expect(mainSheet?.name).toBe("Dự toán kinh phí");
    expect(mainSheet?.mergeData).toEqual([
      { startRow: 0, startColumn: 0, endRow: 0, endColumn: 6 },
    ]);
    expect(mainSheet?.rowData?.[0]?.h).toBe(34);
    expect(mainSheet?.columnData?.[1]?.w).toBe(280);
    expect(mainSheet?.freeze?.ySplit).toBe(2);
    expect(mainSheet?.cellData?.[2]?.[5]?.f).toBe("=D3*E3");
    expect(mainSheet?.cellData?.[6]?.[5]?.f).toBe("=SUM(F3:F6)");

    const vndStyle = wb.styles?.["cellVnd"];
    expect(vndStyle?.n?.pattern).toBe('#,##0" ₫"');
    expect(vndStyle?.bd?.t?.s).toBe(BorderStyleTypes.THIN);

    const noteSheet = wb.sheets?.[wb.sheetOrder![1]];
    expect(noteSheet?.name).toBe("Ghi chú");
    expect(noteSheet?.cellData?.[0]?.[1]?.f).toBe("='Dự toán kinh phí'!F7");
  });

  it("round-trips Univer workbook through XLSX bytes preserving sheets, formulas, merges, cols, and rows", () => {
    const original = createStarterUniverWorkbook("xlsx-du-toan", "rt-wb");
    const bytes = exportUniverDataToXlsxBytes(original);
    expect(bytes.byteLength).toBeGreaterThan(100);

    const reimported = importXlsxBytesToUniverData(bytes, "roundtrip.xlsx");
    expect(reimported.sheetOrder).toHaveLength(2);

    const main = reimported.sheets?.[reimported.sheetOrder![0]];
    expect(main?.name).toBe("Dự toán kinh phí");
    expect(main?.cellData?.[0]?.[0]?.v).toBe("BẢNG DỰ TOÁN KINH PHÍ THỰC HIỆN");
    expect(main?.cellData?.[2]?.[4]?.v).toBe(14500000);
    expect(main?.cellData?.[2]?.[5]?.f).toBe("=D3*E3");
    expect(main?.cellData?.[6]?.[5]?.f).toBe("=SUM(F3:F6)");
    expect(main?.mergeData).toEqual([
      { startRow: 0, startColumn: 0, endRow: 0, endColumn: 6 },
    ]);
    expect(main?.columnData?.[1]?.w).toBeGreaterThanOrEqual(270);
    expect(main?.rowData?.[0]?.h).toBe(34);

    const cellStyle = main?.cellData?.[2]?.[4]?.s;
    const pattern =
      typeof cellStyle === "object" && cellStyle !== null
        ? cellStyle.n?.pattern
        : undefined;
    expect(pattern).toBe('#,##0" ₫"');
  });

  it("converts Rust xlsx-engine WorkbookMetadata and RangeResult into Univer IWorkbookData", () => {
    const meta: RustWorkbookMetadata = {
      sessionId: "sess-1",
      name: "bao-cao.xlsx",
      activeTab: 0,
      styles: [
        {
          fontFamily: "Calibri",
          fontSize: 12,
          bold: true,
          italic: true,
          underline: true,
          strikethrough: true,
          wrapText: true,
          fontColor: "#FFFFFF",
          fillColor: "#1D4ED8",
          horizontalAlignment: "center",
          verticalAlignment: "center",
          numberFormat: '#,##0" ₫"',
          borderTop: { style: "thin", color: "#000000" },
          borderBottom: { style: "medium", color: "#1E293B" },
          borderLeft: { style: "none" },
          borderRight: { style: "dashed", color: "#64748B" },
        },
      ],
      sheets: [
        {
          id: "sh-1",
          name: "Bảng lương",
          rowCount: 10,
          columnCount: 5,
          columnWidths: [
            { startColumn: 0, endColumn: 1, width: 20, hidden: false },
            { startColumn: 2, endColumn: 2, width: 12, hidden: true },
          ],
          defaultRowHeight: 18,
          defaultColumnWidth: 10,
          freeze: { frozenRows: 1, frozenColumns: 2 },
          showGridLines: true,
          zoomScale: 120,
        },
      ],
    };

    const ranges: Record<string, RustRangeResult> = {
      "sh-1": {
        cells: [
          { row: 0, column: 0, value: "Họ tên", styleIndex: 0 },
          { row: 1, column: 0, value: 15000000, formula: "=10000000+5000000" },
          { row: 1, column: 1, value: true },
        ],
        rows: [
          { row: 0, height: 27, customHeight: true, hidden: false },
          { row: 2, height: 15, hidden: true },
        ],
        merges: [{ startRow: 0, startColumn: 0, endRow: 0, endColumn: 2 }],
      },
    };

    const univer = rustWorkbookToUniverData(meta, ranges, "rust-wb");
    expect(univer.id).toBe("rust-wb");
    expect(univer.locale).toBe(LocaleType.VI_VN);

    const st = univer.styles?.["s0"];
    expect(st?.ff).toBe("Calibri");
    expect(st?.fs).toBe(12);
    expect(st?.bl).toBe(BooleanNumber.TRUE);
    expect(st?.it).toBe(BooleanNumber.TRUE);
    expect(st?.ul?.s).toBe(BooleanNumber.TRUE);
    expect(st?.st?.s).toBe(BooleanNumber.TRUE);
    expect(st?.tb).toBe(WrapStrategy.WRAP);
    expect(st?.cl?.rgb).toBe("#FFFFFF");
    expect(st?.bg?.rgb).toBe("#1D4ED8");
    expect(st?.ht).toBe(HorizontalAlign.CENTER);
    expect(st?.vt).toBe(VerticalAlign.MIDDLE);
    expect(st?.n?.pattern).toBe('#,##0" ₫"');
    expect(st?.bd?.t?.s).toBe(BorderStyleTypes.THIN);
    expect(st?.bd?.b?.s).toBe(BorderStyleTypes.MEDIUM);
    expect(st?.bd?.l).toBeUndefined();
    expect(st?.bd?.r?.s).toBe(BorderStyleTypes.DASHED);

    const sh = univer.sheets?.["sh-1"];
    expect(sh?.zoomRatio).toBeCloseTo(1.2);
    expect(sh?.freeze).toEqual({
      startRow: 1,
      startColumn: 2,
      ySplit: 1,
      xSplit: 2,
    });
    expect(sh?.columnData?.[0]?.w).toBe(145);
    expect(sh?.columnData?.[1]?.w).toBe(145);
    expect(sh?.columnData?.[2]?.hd).toBe(BooleanNumber.TRUE);
    expect(sh?.rowData?.[0]?.h).toBe(36);
    expect(sh?.rowData?.[2]?.hd).toBe(BooleanNumber.TRUE);
    expect(sh?.mergeData).toEqual([
      { startRow: 0, startColumn: 0, endRow: 0, endColumn: 2 },
    ]);
    expect(sh?.cellData?.[0]?.[0]).toEqual({
      v: "Họ tên",
      t: CellValueType.STRING,
      s: "s0",
    });
    expect(sh?.cellData?.[1]?.[0]).toEqual({
      f: "=10000000+5000000",
      v: 15000000,
      t: CellValueType.NUMBER,
    });
    expect(sh?.cellData?.[1]?.[1]).toEqual({
      v: true,
      t: CellValueType.BOOLEAN,
    });
  });

  it("exports sheet to UTF-8 BOM CSV with proper RFC 4180 quoting", () => {
    const csv = exportUniverSheetToCsv({
      sheetOrder: ["s1"],
      sheets: {
        s1: {
          id: "s1",
          name: "Test",
          cellData: {
            0: {
              0: { v: "Tên" },
              1: { v: "Ghi chú, đặc biệt" },
            },
            1: {
              0: { v: 'Máy "A"' },
              1: { v: 12345 },
            },
          },
        },
      },
    });
    expect(csv.startsWith("\uFEFF")).toBe(true);
    expect(csv).toBe('\uFEFFTên,"Ghi chú, đặc biệt"\r\n"Máy ""A""",12345');
  });
});
