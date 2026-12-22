import { describe, expect, it } from "vitest";
import {
  buildLabelMatrix,
  buildPositionMatrix,
  dedupeRows,
  fillSeriesLine,
  parseConsolidateReference,
  planDataTable,
  planFillSeries,
  stepDate,
  targetOverlapsSource,
} from "@/modules/xlsx/features/dataTools";
import {
  collectDependents,
  collectPrecedents,
  findFunctionCallAtCaret,
  parseFormulaReferences,
  splitTopLevelArgs,
} from "@/modules/xlsx/features/formulaTools";
import {
  createOutlineState,
  outlineGroups,
  outlineMaxLevel,
} from "@/modules/xlsx/features/outlineModel";
import {
  DEFAULT_PAGE_SETUP,
  bandIndices,
  expandHeaderFooterCodes,
  fitToPageScale,
  paginateSheet,
  type PrintableGrid,
} from "@/modules/xlsx/features/printEngine";

describe("Phase 1B — Data Tools", () => {
  it("removes duplicate rows case-insensitively while preserving header", () => {
    const res = dedupeRows(
      [
        ["Tên", "Mã"],
        ["Hà Nội", "HN"],
        ["hà nội", "hn"],
        ["Đà Nẵng", "DN"],
      ],
      true
    );
    expect(res.removed).toBe(1);
    expect(res.rows).toEqual([
      ["Tên", "Mã"],
      ["Hà Nội", "HN"],
      ["Đà Nẵng", "DN"],
    ]);
  });

  it("supports linear, growth, autofill, and date fill series", () => {
    expect(
      fillSeriesLine([10], 5, {
        direction: "columns",
        type: "linear",
        dateUnit: "day",
        trend: false,
        step: 5,
        stop: 25,
      })
    ).toEqual([10, 15, 20, 25]);

    expect(
      fillSeriesLine([2], 4, {
        direction: "columns",
        type: "growth",
        dateUnit: "day",
        trend: false,
        step: 3,
        stop: null,
      })
    ).toEqual([2, 6, 18, 54]);

    // Jan 31 + 1 month clamps to Feb 28 (non-leap year 2025), then Mar 31
    const jan31 = (Date.UTC(2025, 0, 31) - Date.UTC(1899, 11, 30)) / 86_400_000;
    const feb = stepDate(jan31, "month", 1);
    const febDate = new Date(Date.UTC(1899, 11, 30) + feb * 86_400_000);
    expect(febDate.getUTCMonth()).toBe(1);
    expect(febDate.getUTCDate()).toBe(28);

    const writes = planFillSeries([[1], [null], [null]], {
      direction: "columns",
      type: "linear",
      dateUnit: "day",
      trend: false,
      step: 2,
      stop: null,
    });
    expect(writes).toEqual([{ row: 1, column: 0, values: [[3], [5]] }]);
  });

  it("plans 1-var column, 1-var row, and 2-var Data Tables and catches errors", () => {
    const col = planDataTable(
      { startRow: 0, endRow: 3, startColumn: 0, endColumn: 1 },
      null,
      { row: 0, column: 5 }
    );
    expect(typeof col).toBe("object");
    if (typeof col === "object") {
      expect(col.kind).toBe("column");
      expect(col.resultRows).toBe(3);
      expect(col.resultColumns).toBe(1);
    }

    const grid = planDataTable(
      { startRow: 0, endRow: 2, startColumn: 0, endColumn: 2 },
      { row: 5, column: 0 },
      { row: 6, column: 0 }
    );
    expect(typeof grid).toBe("object");
    if (typeof grid === "object") {
      expect(grid.kind).toBe("grid");
      expect(grid.resultRows).toBe(2);
      expect(grid.resultColumns).toBe(2);
    }

    expect(
      planDataTable(
        { startRow: 0, endRow: 2, startColumn: 0, endColumn: 2 },
        null,
        null
      )
    ).toBe("noInputCell");
    expect(
      planDataTable(
        { startRow: 0, endRow: 2, startColumn: 0, endColumn: 2 },
        { row: 1, column: 1 },
        null
      )
    ).toBe("inputInsideTable");
  });

  it("parses consolidate references and builds position/label matrices", () => {
    expect(parseConsolidateReference("'Báo cáo 1'!$B$2:$D$5")).toEqual({
      sheetName: "Báo cáo 1",
      range: { startRow: 1, endRow: 4, startColumn: 1, endColumn: 3 },
    });
    expect(parseConsolidateReference("bad ref")).toBeNull();

    const areas = [
      { sheetName: "S1", startRow: 0, startColumn: 0, rows: 2, columns: 2 },
      { sheetName: "S2", startRow: 0, startColumn: 0, rows: 2, columns: 2 },
    ];
    const pos = buildPositionMatrix("sum", areas);
    expect(pos[0]?.[0]?.f).toBe("=SUM(S1!A1,S2!A1)");
    expect(pos[1]?.[1]?.f).toBe("=SUM(S1!B2,S2!B2)");

    const byLabel = buildLabelMatrix("sum", areas, [["A", "B"], ["B", "C"]], {
      row: 0,
      column: 4,
    });
    expect(Array.isArray(byLabel)).toBe(true);
    if (Array.isArray(byLabel)) {
      expect(byLabel.map((r) => r[0]?.v)).toEqual(["A", "B", "C"]);
      expect(byLabel[1]?.[1]?.f).toContain("SUMIF(S1!$A$1:$A$2");
      expect(byLabel[1]?.[1]?.f).toContain("SUMIF(S2!$A$1:$A$2");
    }

    expect(
      targetOverlapsSource(areas, "S1", { row: 1, column: 1, rows: 2, columns: 2 })
    ).toBe(true);
    expect(
      targetOverlapsSource(areas, "S1", { row: 5, column: 5, rows: 2, columns: 2 })
    ).toBe(false);
  });
});

describe("Phase 1B — Formula Tools", () => {
  it("parses formula references and audits precedents and dependents", () => {
    const refs = parseFormulaReferences('=SUM(A1:A3, "B1", Sheet2!C4)');
    expect(refs).toHaveLength(2);
    expect(refs[0]?.qualifier).toBeUndefined();
    expect(refs[1]?.qualifier).toBe("Sheet2");

    const prec = collectPrecedents("=A1+Sheet2!B2+A1", "Sheet1", {
      lastRow: 10,
      lastColumn: 5,
      maxRows: 100,
      maxColumns: 26,
    });
    expect(prec.areas).toHaveLength(1);
    expect(prec.offSheet).toBe(1);

    const deps = collectDependents(
      {
        sheets: {
          s1: {
            name: "Sheet1",
            cellData: {
              0: { 0: { f: "" }, 1: { f: "=A1*2" } },
              1: { 0: { f: "=SUM(A1:C1)" } },
            },
          },
          s2: {
            name: "Sheet2",
            cellData: {
              0: { 0: { f: "=Sheet1!A1+1" } },
            },
          },
        },
      },
      "Sheet1",
      { row: 0, column: 0 }
    );
    expect(deps.cells).toEqual([
      { row: 0, column: 1 },
      { row: 1, column: 0 },
    ]);
    expect(deps.offSheet).toBe(1);
  });

  it("splits top-level arguments and locates function call at caret", () => {
    expect(splitTopLevelArgs('A1, "x, y", SUM(B1, B2)')).toEqual([
      "A1",
      '"x, y"',
      "SUM(B1, B2)",
    ]);
    const call = findFunctionCallAtCaret("=IF(SUM(A1:A3)>0, 1, 2)", 10);
    expect(call?.name).toBe("SUM");
    expect(call?.args).toEqual(["A1:A3"]);
  });
});

describe("Phase 1B — Outline & Print Engine", () => {
  it("builds nested outline groups and tracks max level", () => {
    const state = createOutlineState();
    state.rows.set(1, { level: 1, collapsed: false });
    state.rows.set(2, { level: 2, collapsed: true });
    state.rows.set(3, { level: 1, collapsed: false });
    expect(outlineMaxLevel(state.rows)).toBe(2);
    const groups = outlineGroups(state.rows, true, (i) => i === 2);
    expect(groups).toHaveLength(2);
    expect(groups[0]).toMatchObject({ level: 1, start: 1, end: 3, summary: 4, collapsed: false });
    expect(groups[1]).toMatchObject({ level: 2, start: 2, end: 2, summary: 3, collapsed: true });
  });

  it("expands Excel header/footer codes including page offsets", () => {
    const text = expandHeaderFooterCodes("Trang &P+1 / &N — &F (&A) && Done", {
      page: 2,
      total: 5,
      date: new Date(2026, 0, 1),
      fileName: "bao-cao.xlsx",
      sheetName: "TongHop",
    });
    expect(text).toBe("Trang 3 / 5 — bao-cao.xlsx (TongHop) & Done");
  });

  it("bands rows, computes fit-to-page scale, and paginates a printable grid", () => {
    const bands = bandIndices([0, 1, 2, 3], () => 30, 70);
    expect(bands).toEqual([
      { start: 0, end: 1 },
      { start: 2, end: 3 },
    ]);

    const scale = fitToPageScale({
      printableWidthPt: 500,
      printableHeightPt: 700,
      fitToWidth: 1,
      fitToHeight: 1,
      contentWidthPt: 1000,
      areas: [{ repeatedHeightPt: 0, rowHeightsPt: Array(20).fill(30) }],
    });
    expect(scale).toBeCloseTo(0.5, 2);

    const grid: PrintableGrid = {
      rowCount: 30,
      colCount: 4,
      rowHeightsPt: Array(30).fill(40),
      colWidthsPt: Array(4).fill(100),
      cells: Array.from({ length: 30 }, () =>
        Array.from({ length: 4 }, () => ({ text: "data" }))
      ),
    };
    const paged = paginateSheet(grid, DEFAULT_PAGE_SETUP);
    expect(paged.pages.length).toBeGreaterThanOrEqual(2);
    expect(paged.scale).toBeGreaterThan(0);
  });
});
