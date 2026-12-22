/// Pure PivotTable aggregation engine + Univer writer (offline, zero AI).

import { parseReference } from "@/modules/xlsx/ribbon/ribbonUtils";
import { getCtx, type SheetsApi } from "@/modules/xlsx/ribbon/sheetCommands";

export type PivotAgg = "sum" | "count" | "average" | "min" | "max";

export const PIVOT_AGG_LABELS: Record<PivotAgg, string> = {
  sum: "Tổng (SUM)",
  count: "Đếm (COUNT)",
  average: "Trung bình (AVERAGE)",
  min: "Nhỏ nhất (MIN)",
  max: "Lớn nhất (MAX)",
};

export interface PivotField {
  readonly colIndex: number;
  readonly label: string;
}

export interface PivotValueSpec {
  readonly colIndex: number;
  readonly label: string;
  readonly agg: PivotAgg;
}

export interface PivotFilterSpec {
  readonly colIndex: number;
  readonly excluded: string[];
}

export interface PivotConfig {
  id: string;
  sourceSheetName: string;
  sourceRange: string;
  targetSheetId: string;
  targetCell: string; // e.g. "A1" or "NEW_SHEET"
  rowFields: number[];
  colFields: number[];
  valueFields: PivotValueSpec[];
  filters: PivotFilterSpec[];
  showRowTotals: boolean;
  showColTotals: boolean;
}

export interface PivotComputedRow {
  cells: (string | number | null)[];
  isTotal?: boolean;
}

export interface PivotComputedTable {
  headers: string[];
  rows: PivotComputedRow[];
}

function toNumber(v: unknown): number | null {
  if (typeof v === "number" && Number.isFinite(v)) return v;
  if (typeof v === "string") {
    const n = Number(v.trim().replaceAll(",", ""));
    if (v.trim() !== "" && Number.isFinite(n)) return n;
  }
  return null;
}

function aggregate(values: readonly unknown[], agg: PivotAgg): number {
  if (agg === "count") {
    return values.filter((v) => v !== null && v !== undefined && String(v).trim() !== "").length;
  }
  const nums: number[] = [];
  for (const v of values) {
    const n = toNumber(v);
    if (n !== null) nums.push(n);
  }
  if (nums.length === 0) return 0;
  if (agg === "sum") return nums.reduce((s, n) => s + n, 0);
  if (agg === "average") return nums.reduce((s, n) => s + n, 0) / nums.length;
  if (agg === "min") return Math.min(...nums);
  return Math.max(...nums);
}

export function computePivotTable(
  sourceGrid: readonly (readonly unknown[])[],
  config: Pick<
    PivotConfig,
    "rowFields" | "colFields" | "valueFields" | "filters" | "showRowTotals" | "showColTotals"
  >
): PivotComputedTable {
  if (sourceGrid.length < 2 || config.valueFields.length === 0) {
    return { headers: [], rows: [] };
  }

  const headerRow = sourceGrid[0]!;
  const rawRecords = sourceGrid.slice(1);

  // Apply exclusions from filters
  const records = rawRecords.filter((rec) => {
    for (const flt of config.filters) {
      if (flt.excluded.length === 0) continue;
      const val = String(rec[flt.colIndex] ?? "").trim();
      if (flt.excluded.includes(val)) return false;
    }
    return true;
  });

  const fieldLabel = (colIdx: number) => {
    const raw = headerRow[colIdx];
    return raw !== null && raw !== undefined && String(raw).trim() !== ""
      ? String(raw).trim()
      : `Cột ${colIdx + 1}`;
  };

  const rowKeyOf = (rec: readonly unknown[]) =>
    config.rowFields.length === 0
      ? "Tất cả"
      : config.rowFields.map((c) => String(rec[c] ?? "(Trống)").trim() || "(Trống)").join(" / ");

  const colKeyOf = (rec: readonly unknown[]) =>
    config.colFields.length === 0
      ? ""
      : config.colFields.map((c) => String(rec[c] ?? "(Trống)").trim() || "(Trống)").join(" / ");

  const rowKeys: string[] = [];
  const rowKeySet = new Set<string>();
  const colKeys: string[] = [];
  const colKeySet = new Set<string>();
  const buckets = new Map<string, unknown[][]>();

  for (const rec of records) {
    const rk = rowKeyOf(rec);
    const ck = colKeyOf(rec);
    if (!rowKeySet.has(rk)) {
      rowKeySet.add(rk);
      rowKeys.push(rk);
    }
    if (!colKeySet.has(ck)) {
      colKeySet.add(ck);
      colKeys.push(ck);
    }
    const bk = `${rk}\0${ck}`;
    const list = buckets.get(bk);
    if (list) list.push([...rec]);
    else buckets.set(bk, [[...rec]]);
  }

  rowKeys.sort((a, b) => a.localeCompare(b, "vi"));
  if (config.colFields.length > 0) colKeys.sort((a, b) => a.localeCompare(b, "vi"));

  const rowHeaderLabel =
    config.rowFields.length > 0 ? config.rowFields.map(fieldLabel).join(" / ") : "Nhóm";

  const headers: string[] = [rowHeaderLabel];
  for (const ck of colKeys) {
    for (const vf of config.valueFields) {
      const vLabel = `${vf.label} (${vf.agg.toUpperCase()})`;
      headers.push(ck ? `${ck} — ${vLabel}` : vLabel);
    }
  }
  const hasRowTotals = config.colFields.length > 0 && config.showRowTotals;
  if (hasRowTotals) {
    for (const vf of config.valueFields) {
      headers.push(`Tổng ${vf.label}`);
    }
  }

  const rows: PivotComputedRow[] = [];
  for (const rk of rowKeys) {
    const cells: (string | number | null)[] = [rk];
    const allRowRecs: unknown[][] = [];
    for (const ck of colKeys) {
      const recs = buckets.get(`${rk}\0${ck}`) ?? [];
      allRowRecs.push(...recs);
      for (const vf of config.valueFields) {
        const vals = recs.map((r) => r[vf.colIndex]);
        cells.push(recs.length === 0 ? 0 : aggregate(vals, vf.agg));
      }
    }
    if (hasRowTotals) {
      for (const vf of config.valueFields) {
        cells.push(aggregate(allRowRecs.map((r) => r[vf.colIndex]), vf.agg));
      }
    }
    rows.push({ cells });
  }

  if (config.showColTotals && rows.length > 0) {
    const totalCells: (string | number | null)[] = ["Tổng cộng"];
    for (const ck of colKeys) {
      const colRecs = rowKeys.flatMap((rk) => buckets.get(`${rk}\0${ck}`) ?? []);
      for (const vf of config.valueFields) {
        totalCells.push(aggregate(colRecs.map((r) => r[vf.colIndex]), vf.agg));
      }
    }
    if (hasRowTotals) {
      for (const vf of config.valueFields) {
        totalCells.push(aggregate(records.map((r) => r[vf.colIndex]), vf.agg));
      }
    }
    rows.push({ cells: totalCells, isTotal: true });
  }

  return { headers, rows };
}

export function readPivotSourceFields(
  api: SheetsApi,
  sourceSheetName: string,
  sourceRange: string
): PivotField[] {
  const ctx = getCtx(api);
  if (!ctx) return [];
  const ws =
    ctx.wb.getSheets().find((s) => s.getSheetName() === sourceSheetName) ?? ctx.ws;
  const block = parseReference(sourceRange, {
    maxRows: ws.getMaxRows(),
    maxColumns: ws.getMaxColumns(),
  });
  if (!block) return [];
  const colCount = block.endColumn - block.startColumn + 1;
  const row0 = ws.getRange(block.startRow, block.startColumn, 1, colCount).getValues()[0] ?? [];
  return row0.map((v, i) => ({
    colIndex: i,
    label: v !== null && v !== undefined && String(v).trim() !== "" ? String(v).trim() : `Cột ${i + 1}`,
  }));
}

export function writePivotToSheet(api: SheetsApi, config: PivotConfig): string | null {
  const ctx = getCtx(api);
  if (!ctx) return "Sổ làm việc chưa sẵn sàng.";

  const sourceWs =
    ctx.wb.getSheets().find((s) => s.getSheetName() === config.sourceSheetName) ?? ctx.ws;
  const block = parseReference(config.sourceRange, {
    maxRows: sourceWs.getMaxRows(),
    maxColumns: sourceWs.getMaxColumns(),
  });
  if (!block) return "Vùng dữ liệu nguồn Pivot không hợp lệ.";

  const rowCount = Math.min(2000, block.endRow - block.startRow + 1);
  const colCount = Math.min(50, block.endColumn - block.startColumn + 1);
  if (rowCount < 2) return "Vùng dữ liệu nguồn phải có ít nhất 1 hàng tiêu đề và 1 hàng dữ liệu.";

  const sourceGrid = sourceWs
    .getRange(block.startRow, block.startColumn, rowCount, colCount)
    .getValues();
  const table = computePivotTable(sourceGrid, config);
  if (table.headers.length === 0) {
    return "Hãy chọn ít nhất 1 trường Giá trị để tổng hợp PivotTable.";
  }

  let targetWs =
    ctx.wb.getSheets().find((s) => s.getSheetId() === config.targetSheetId) ?? ctx.ws;
  let startRow = 0;
  let startCol = 0;

  if (config.targetCell === "NEW_SHEET") {
    const existingNames = new Set(ctx.wb.getSheets().map((s) => s.getSheetName()));
    let n = 1;
    let name = `PivotTable ${n}`;
    while (existingNames.has(name)) {
      n += 1;
      name = `PivotTable ${n}`;
    }
    targetWs = ctx.wb.insertSheet(name);
    config.targetSheetId = targetWs.getSheetId();
    config.targetCell = "A1";
    targetWs.activate();
  } else {
    const tBlock = parseReference(config.targetCell, {
      maxRows: targetWs.getMaxRows(),
      maxColumns: targetWs.getMaxColumns(),
    });
    if (!tBlock) return "Ô đích Pivot không hợp lệ (ví dụ: F2).";
    startRow = tBlock.startRow;
    startCol = tBlock.startColumn;
  }

  const outRows = [table.headers, ...table.rows.map((r) => r.cells)];
  const rCount = outRows.length;
  const cCount = table.headers.length;

  const targetRange = targetWs.getRange(startRow, startCol, rCount, cCount);
  targetRange.setValues(outRows.map((row) => row.map((v) => ({ v }))));

  // Style header & grand total row
  const headerRange = targetWs.getRange(startRow, startCol, 1, cCount);
  headerRange.setBackground("#107C41");
  headerRange.setFontColor("#FFFFFF");
  headerRange.setFontWeight("bold");

  if (config.showColTotals && table.rows.length > 0 && table.rows[table.rows.length - 1]?.isTotal) {
    const totalRange = targetWs.getRange(startRow + rCount - 1, startCol, 1, cCount);
    totalRange.setBackground("#DCFCE7");
    totalRange.setFontWeight("bold");
  }

  return null;
}
