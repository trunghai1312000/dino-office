import { describe, expect, it } from "vitest";
import {
  FUNCTION_CATEGORIES,
  SHEET_THEMES,
  blockToA1,
  buildNumberPattern,
  clampZoomPercent,
  columnIndex,
  columnLabel,
  computeSelectionStats,
  normalizeHex,
  numberFormatId,
  parseReference,
  planAutoSum,
  stepFontSize,
} from "@/modules/xlsx/ribbon/ribbonUtils";

describe("ribbonUtils", () => {
  it("steps the font size along Excel's ladder", () => {
    expect(stepFontSize(11, 1)).toBe(12);
    expect(stepFontSize(11, -1)).toBe(10.5);
    expect(stepFontSize(72, 1)).toBe(82);
    expect(stepFontSize(8, -1)).toBe(7);
    expect(stepFontSize(Number.NaN, 1)).toBe(12);
  });

  it("converts column labels both ways", () => {
    expect(columnLabel(0)).toBe("A");
    expect(columnLabel(25)).toBe("Z");
    expect(columnLabel(26)).toBe("AA");
    expect(columnLabel(701)).toBe("ZZ");
    expect(columnIndex("AA")).toBe(26);
    expect(columnIndex("zz")).toBe(701);
  });

  it("parses A1 references, ranges, whole columns and rows", () => {
    expect(parseReference("B2")).toEqual({ startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 });
    expect(parseReference("$D$5:b2")).toEqual({ startRow: 1, endRow: 4, startColumn: 1, endColumn: 3 });
    expect(parseReference("A:C", { maxRows: 100, maxColumns: 26 })).toEqual({
      startRow: 0,
      endRow: 99,
      startColumn: 0,
      endColumn: 2,
    });
    expect(parseReference("3:5", { maxRows: 100, maxColumns: 26 })?.endColumn).toBe(25);
    expect(parseReference("ZZ9", { maxRows: 100, maxColumns: 26 })).toBeNull();
    expect(parseReference("hello")).toBeNull();
    expect(parseReference("")).toBeNull();
    expect(blockToA1({ startRow: 1, endRow: 4, startColumn: 1, endColumn: 3 })).toBe("B2:D5");
    expect(blockToA1({ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 })).toBe("A1");
  });

  it("builds number format codes", () => {
    expect(buildNumberPattern({ category: "number", decimals: 2, thousands: true })).toBe("#,##0.00");
    expect(buildNumberPattern({ category: "number", decimals: 0, thousands: false })).toBe("0");
    expect(buildNumberPattern({ category: "percent", decimals: 1, thousands: false })).toBe("0.0%");
    expect(
      buildNumberPattern({ category: "currency", decimals: 0, thousands: false, symbol: "₫" })
    ).toBe('#,##0" ₫"');
    expect(
      buildNumberPattern({ category: "currency", decimals: 2, thousands: true, symbol: "$" })
    ).toBe('"$"#,##0.00');
  });

  it("normalises hex colours", () => {
    expect(normalizeHex("#abc")).toBe("#AABBCC");
    expect(normalizeHex("1f3864")).toBe("#1F3864");
    expect(normalizeHex("red")).toBeNull();
    expect(normalizeHex(null)).toBeNull();
  });

  it("clamps zoom to Excel's range", () => {
    expect(clampZoomPercent(5)).toBe(10);
    expect(clampZoomPercent(999)).toBe(400);
    expect(clampZoomPercent(84.4)).toBe(84);
    expect(clampZoomPercent(Number.NaN)).toBe(100);
  });

  it("detects the number-format category", () => {
    expect(numberFormatId(undefined)).toBe("general");
    expect(numberFormatId("General")).toBe("general");
    expect(numberFormatId("0.0%")).toBe("percent");
    expect(numberFormatId('#,##0" ₫"')).toBe("currency");
    expect(numberFormatId("dd/mm/yyyy")).toBe("short-date");
    expect(numberFormatId("@")).toBe("text");
    expect(numberFormatId("0.000")).toBe("custom");
  });

  it("plans AutoSum placements", () => {
    const none = () => false;
    // multi-row block → total under each column
    expect(
      planAutoSum("SUM", { startRow: 1, endRow: 3, startColumn: 0, endColumn: 1 }, none)
    ).toEqual([
      { row: 4, column: 0, formula: "=SUM(A2:A4)" },
      { row: 4, column: 1, formula: "=SUM(B2:B4)" },
    ]);
    // single row, many columns → right of block
    expect(
      planAutoSum("AVERAGE", { startRow: 0, endRow: 0, startColumn: 0, endColumn: 2 }, none)
    ).toEqual([{ row: 0, column: 3, formula: "=AVERAGE(A1:C1)" }]);
    // single cell with numbers above
    const above = (r: number, c: number) => c === 0 && r >= 0 && r <= 2;
    expect(
      planAutoSum("MAX", { startRow: 3, endRow: 3, startColumn: 0, endColumn: 0 }, above)
    ).toEqual([{ row: 3, column: 0, formula: "=MAX(A1:A3)" }]);
    // single cell with numbers to the left
    const left = (r: number, c: number) => r === 0 && c < 2;
    expect(
      planAutoSum("COUNT", { startRow: 0, endRow: 0, startColumn: 2, endColumn: 2 }, left)
    ).toEqual([{ row: 0, column: 2, formula: "=COUNT(A1:B1)" }]);
    // nothing around
    expect(
      planAutoSum("MIN", { startRow: 5, endRow: 5, startColumn: 5, endColumn: 5 }, none)
    ).toEqual([{ row: 5, column: 5, formula: "=MIN()" }]);
  });

  it("computes selection statistics across mixed values", () => {
    expect(computeSelectionStats([])).toEqual({
      count: 0,
      numericCount: 0,
      sum: 0,
      average: 0,
      min: 0,
      max: 0,
    });

    expect(
      computeSelectionStats(["Tiêu đề", null, "", undefined, 10, -5, 25, "abc"])
    ).toEqual({
      count: 5,
      numericCount: 3,
      sum: 30,
      average: 10,
      min: -5,
      max: 25,
    });

    expect(computeSelectionStats(["a", "b", ""])).toEqual({
      count: 2,
      numericCount: 0,
      sum: 0,
      average: 0,
      min: 0,
      max: 0,
    });
  });

  it("provides valid theme presets and function categories", () => {
    expect(SHEET_THEMES.length).toBeGreaterThanOrEqual(5);
    const themeIds = new Set(SHEET_THEMES.map((t) => t.id));
    expect(themeIds.size).toBe(SHEET_THEMES.length);
    for (const theme of SHEET_THEMES) {
      expect(normalizeHex(theme.headerBg)).not.toBeNull();
      expect(normalizeHex(theme.headerFg)).not.toBeNull();
      expect(normalizeHex(theme.accentBg)).not.toBeNull();
      expect(theme.fontFamily.trim().length).toBeGreaterThan(0);
    }

    expect(FUNCTION_CATEGORIES.length).toBe(6);
    for (const cat of FUNCTION_CATEGORIES) {
      expect(cat.functions.length).toBeGreaterThanOrEqual(6);
    }
  });
});
