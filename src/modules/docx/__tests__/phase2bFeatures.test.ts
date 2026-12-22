import { describe, expect, it } from "vitest";
import { latexToOmml, ommlToMathML } from "@/engines/docx-engine/math";
import {
  buildAutoTocHtml,
  buildBibliographyHtml,
  buildCitationInlineHtml,
  formatCaptionHtml,
  formatNoteMarker,
  normalizeBookmarkName,
  type SourceInfo,
} from "@/modules/docx/features/referenceEngine";
import {
  cellNumber,
  compareTableCellValues,
  evaluateTableFormula,
  suggestDefaultFormula,
  type FormulaGrid,
} from "@/modules/docx/features/tableFormulaEngine";

function makeGrid(data: string[][]): FormulaGrid {
  return {
    rows: data.length,
    cols: data[0]?.length ?? 0,
    text: (r, c) => data[r]?.[c] ?? null,
  };
}

describe("Phase 2B — Table Formula Engine", () => {
  it("evaluates SUM(ABOVE), AVERAGE(LEFT), MAX(A1:B2), IF, and formats numbers", () => {
    const grid = makeGrid([
      ["10", "20", ""],
      ["30", "40", ""],
      ["", "", ""],
    ]);

    const sumAbove = evaluateTableFormula('=SUM(ABOVE) \\# "#,##0.00"', grid, {
      row: 2,
      col: 0,
    });
    expect(sumAbove).toEqual({ value: 40, formatted: "40.00" });

    const avgLeft = evaluateTableFormula('=AVERAGE(LEFT) \\# "0.00"', grid, {
      row: 1,
      col: 2,
    });
    expect(avgLeft).toEqual({ value: 35, formatted: "35.00" });

    const maxRange = evaluateTableFormula('=MAX(A1:B2) \\# "0"', grid, {
      row: 2,
      col: 2,
    });
    expect(maxRange).toEqual({ value: 40, formatted: "40" });

    const ifRes = evaluateTableFormula('=IF(A1>5, 0.25, 0) \\# "0%"', grid, {
      row: 2,
      col: 2,
    });
    expect(ifRes).toEqual({ value: 0.25, formatted: "25%" });
  });

  it("parses formatted currency and parenthesized negatives, and suggests defaults", () => {
    expect(cellNumber("$1,234.50")).toBe(1234.5);
    expect(cellNumber("(50)")).toBe(-50);
    expect(cellNumber("Chưa có")).toBeNull();

    const grid = makeGrid([
      ["100", ""],
      ["200", ""],
      ["", ""],
    ]);
    expect(suggestDefaultFormula(grid, { row: 2, col: 0 })).toBe("=SUM(ABOVE)");
    expect(suggestDefaultFormula(grid, { row: 1, col: 1 })).toBe("=SUM(LEFT)");
  });

  it("compares Vietnamese text, numbers, and dd/mm/yyyy dates", () => {
    expect(compareTableCellValues("Dân sự", "Đảng bộ", "text")).toBeLessThan(0);
    expect(compareTableCellValues("(50)", "10", "number")).toBeLessThan(0);
    expect(compareTableCellValues("01/02/2026", "15/01/2026", "date")).toBeGreaterThan(0);
  });
});

describe("Phase 2B — Equation Engine (OMML <-> MathML Core)", () => {
  it("converts quadratic formula and summation LaTeX to valid MathML", () => {
    const qOmml = `<m:oMath>${latexToOmml("x = \\frac{-b \\pm \\sqrt{b^2 - 4ac}}{2a}")}</m:oMath>`;
    const qMathml = ommlToMathML(qOmml);
    expect(qMathml).toContain("<math");
    expect(qMathml).toContain("<mfrac>");
    expect(qMathml).toContain("<msqrt>");

    const sOmml = `<m:oMath>${latexToOmml("\\sum_{k=1}^{n} k^2")}</m:oMath>`;
    const sMathml = ommlToMathML(sOmml);
    expect(sMathml).toContain("<math");
    expect(sMathml).toContain("∑");
  });
});

describe("Phase 2B — Reference Engine (Notes, TOC, Captions, Citations)", () => {
  it("formats footnote/endnote markers across all 4 formats", () => {
    expect(formatNoteMarker(3, "decimal")).toBe("3");
    expect(formatNoteMarker(2, "lower-alpha")).toBe("b");
    expect(formatNoteMarker(4, "lower-roman")).toBe("iv");
    expect(formatNoteMarker(2, "symbol")).toBe("†");
  });

  it("builds Auto TOC, Caption HTML, and normalizes bookmark names", () => {
    const toc = buildAutoTocHtml(
      [
        { level: 1, text: "I. Mở đầu", pos: 1, pageApprox: 1 },
        { level: 2, text: "1. Bối cảnh", pos: 20, pageApprox: 2 },
      ],
      { style: "formal", showPageNumbers: true }
    );
    expect(toc).toContain("data-docx-toc-title=\"true\"");
    expect(toc).toContain("I. Mở đầu");
    expect(toc).toContain("........");

    const cap = formatCaptionHtml("Hình", 2, "Sơ đồ <luồng>", ":");
    expect(cap).toContain('data-caption-label="Hình"');
    expect(cap).toContain("Sơ đồ &lt;luồng&gt;");
    expect(normalizeBookmarkName("Mục 1 Giới thiệu!")).toBe("Mục_1_Giới_thiệu");
  });

  it("formats APA and IEEE citations and bibliography entries via docx-engine", () => {
    const sources: SourceInfo[] = [
      {
        tag: "Nguyen2025",
        type: "Book",
        author: "Nguyen, Hai",
        title: "Kiến trúc văn phòng số",
        year: "2025",
        publisher: "NXB Thông tin",
        city: "Hà Nội",
      },
    ];
    const apaCite = buildCitationInlineHtml(sources[0]!, sources, "apa");
    expect(apaCite).toContain("Nguyen");
    expect(apaCite).toContain("2025");

    const ieeeCite = buildCitationInlineHtml(sources[0]!, sources, "ieee");
    expect(ieeeCite).toContain("[1]");

    const bib = buildBibliographyHtml(sources, "apa");
    expect(bib).toContain("TÀI LIỆU THAM KHẢO");
    expect(bib).toContain("Kiến trúc văn phòng số");
    expect(bib).toContain("NXB Thông tin");
  });
});
