/// Pure Data & What-If Analysis engines + Univer executors ported from
/// GenOffice Sheets (Apache-2.0, zero AI, zero @genoffice/* imports).

import { columnLabel, parseReference } from "@/modules/xlsx/ribbon/ribbonUtils";
import { calculateNow, getCtx, primaryBlock, type SheetsApi } from "@/modules/xlsx/ribbon/sheetCommands";

/* --------------------------- Remove Duplicates ---------------------------- */

export type DedupeValue = string | number | boolean | null;

export function dedupeRows(
  rows: ReadonlyArray<ReadonlyArray<DedupeValue>>,
  hasHeader: boolean,
  keyColumns?: readonly number[]
): { rows: DedupeValue[][]; removed: number } {
  const kept: DedupeValue[][] = [];
  const seen = new Set<string>();
  let removed = 0;
  for (const [index, row] of rows.entries()) {
    if (hasHeader && index === 0) {
      kept.push([...row]);
      continue;
    }
    const cols =
      keyColumns && keyColumns.length > 0
        ? keyColumns.map((ci) => row[ci] ?? null)
        : row;
    const key = JSON.stringify(
      cols.map((value) => (typeof value === "string" ? value.toLowerCase() : value))
    );
    if (seen.has(key)) {
      removed += 1;
      continue;
    }
    seen.add(key);
    kept.push([...row]);
  }
  return { rows: kept, removed };
}

function toDedupeValue(v: unknown): DedupeValue {
  if (v === null || v === undefined || v === "") return null;
  if (typeof v === "string" || typeof v === "number" || typeof v === "boolean") return v;
  return String(v);
}

export function applyRemoveDuplicates(
  api: SheetsApi,
  hasHeader: boolean,
  keyColumns?: readonly number[]
): { removed: number; remaining: number; error?: string } {
  const ctx = getCtx(api);
  const block = primaryBlock(api);
  if (!ctx || !block) {
    return { removed: 0, remaining: 0, error: "Hãy chọn vùng dữ liệu trước khi xóa trùng lặp." };
  }
  const rowCount = block.endRow - block.startRow + 1;
  const colCount = block.endColumn - block.startColumn + 1;
  if (rowCount < (hasHeader ? 2 : 1)) {
    return { removed: 0, remaining: rowCount, error: "Vùng chọn cần có ít nhất 2 hàng dữ liệu." };
  }
  const range = ctx.ws.getRange(block.startRow, block.startColumn, rowCount, colCount);
  const rawGrid = range.getValues();
  const normalized: DedupeValue[][] = rawGrid.map((row) => row.map(toDedupeValue));
  const result = dedupeRows(normalized, hasHeader, keyColumns);
  if (result.removed === 0) {
    return { removed: 0, remaining: result.rows.length };
  }
  const padded: DedupeValue[][] = [...result.rows];
  while (padded.length < rowCount) {
    padded.push(Array.from({ length: colCount }, () => null));
  }
  range.setValues(padded.map((row) => row.map((v) => ({ v }))));
  return { removed: result.removed, remaining: result.rows.length };
}

/* ------------------------------ Fill Series ------------------------------- */

export const DATE_1904_OFFSET = 1462;
export type FillSeriesDirection = "rows" | "columns";
export type FillSeriesType = "linear" | "growth" | "date" | "autofill";
export type FillSeriesDateUnit = "day" | "weekday" | "month" | "year";

export interface FillSeriesOptions {
  readonly direction: FillSeriesDirection;
  readonly type: FillSeriesType;
  readonly dateUnit: FillSeriesDateUnit;
  readonly trend: boolean;
  readonly step: number;
  readonly stop: number | null;
  readonly date1904?: boolean;
}

export const FILL_SERIES_OPEN_ENDED_LIMIT = 10_000;
const DAY_MS = 86_400_000;
const SERIAL_EPOCH_MS = Date.UTC(1899, 11, 30);

function epochMs(date1904: boolean): number {
  return SERIAL_EPOCH_MS + (date1904 ? DATE_1904_OFFSET * DAY_MS : 0);
}

function serialToDate(serial: number, date1904: boolean): Date {
  return new Date(epochMs(date1904) + Math.floor(serial) * DAY_MS);
}

function dateToSerial(date: Date, fraction: number, date1904: boolean): number {
  return (date.getTime() - epochMs(date1904)) / DAY_MS + fraction;
}

function addMonths(serial: number, months: number, date1904: boolean): number {
  const fraction = serial - Math.floor(serial);
  const date = serialToDate(serial, date1904);
  const day = date.getUTCDate();
  const target = new Date(Date.UTC(date.getUTCFullYear(), date.getUTCMonth() + months, 1));
  const lastDay = new Date(
    Date.UTC(target.getUTCFullYear(), target.getUTCMonth() + 1, 0)
  ).getUTCDate();
  target.setUTCDate(Math.min(day, lastDay));
  return dateToSerial(target, fraction, date1904);
}

function addWeekdays(serial: number, count: number, date1904: boolean): number {
  const sign = Math.sign(count);
  let remaining = Math.abs(count);
  let current = serial;
  while (remaining > 0) {
    current += sign;
    const weekday = serialToDate(current, date1904).getUTCDay();
    if (weekday !== 0 && weekday !== 6) remaining -= 1;
  }
  return current;
}

export function stepDate(
  serial: number,
  unit: FillSeriesDateUnit,
  step: number,
  date1904 = false
): number {
  switch (unit) {
    case "day":
      return serial + step;
    case "weekday":
      return addWeekdays(serial, step, date1904);
    case "month":
      return addMonths(serial, step, date1904);
    case "year":
      return addMonths(serial, step * 12, date1904);
  }
}

function linearFit(values: readonly number[], fallbackSlope: number): [number, number] {
  const n = values.length;
  if (n < 2) return [values[0] ?? 0, fallbackSlope];
  const meanX = (n - 1) / 2;
  const meanY = values.reduce((sum, value) => sum + value, 0) / n;
  let numerator = 0;
  let denominator = 0;
  values.forEach((value, index) => {
    numerator += (index - meanX) * (value - meanY);
    denominator += (index - meanX) ** 2;
  });
  const slope = numerator / denominator;
  return [meanY - slope * meanX, slope];
}

function passesStop(value: number, stop: number | null, ascending: boolean): boolean {
  if (stop === null) return false;
  return ascending ? value > stop : value < stop;
}

export function fillSeriesLine(
  seeds: readonly number[],
  length: number,
  options: FillSeriesOptions
): number[] {
  const start = seeds[0];
  if (start === undefined || length <= 0) return [];
  const { type, step, stop } = options;
  if (options.trend && (type === "linear" || type === "growth")) {
    if (type === "growth" && seeds.some((value) => value <= 0)) return [...seeds];
    const [intercept, slope] = linearFit(
      type === "growth" ? seeds.map(Math.log) : seeds,
      type === "growth" ? Math.log(step > 0 ? step : 1) : step
    );
    const fitted: number[] = [];
    for (let index = 0; index < length; index += 1) {
      const raw = intercept + slope * index;
      const value = type === "growth" ? Math.exp(raw) : raw;
      const previous = fitted[fitted.length - 1];
      if (
        !Number.isFinite(value) ||
        (previous !== undefined && passesStop(value, stop, value >= previous))
      ) {
        break;
      }
      fitted.push(value);
    }
    return fitted;
  }
  const values: number[] = [start];
  if (type === "autofill") {
    const inferred = seeds.length >= 2 ? (seeds[1] ?? start) - start : 1;
    values.push(...seeds.slice(1));
    while (values.length < length) {
      const next = (values[values.length - 1] ?? start) + inferred;
      if (passesStop(next, stop, inferred >= 0)) break;
      values.push(next);
    }
    return values;
  }
  let current = start;
  for (let index = 1; index < length; index += 1) {
    const previous = current;
    switch (type) {
      case "linear":
        current += step;
        break;
      case "growth":
        current *= step;
        break;
      case "date":
        current =
          options.dateUnit === "month" || options.dateUnit === "year"
            ? stepDate(start, options.dateUnit, step * index, options.date1904 ?? false)
            : stepDate(current, options.dateUnit, step, options.date1904 ?? false);
        break;
    }
    if (!Number.isFinite(current) || passesStop(current, stop, current >= previous)) break;
    values.push(current);
  }
  return values;
}

export function parseSeriesNumber(
  text: string,
  allowDate: boolean,
  date1904 = false
): number | null {
  const trimmed = text.trim();
  if (trimmed === "") return null;
  const numeric = Number(trimmed.replace(",", "."));
  if (Number.isFinite(numeric)) return numeric;
  if (!allowDate) return null;
  const iso = /^(\d{4})-(\d{2})-(\d{2})$/.exec(trimmed);
  const parsed = new Date(trimmed);
  if (Number.isNaN(parsed.getTime())) return null;
  const utc = iso
    ? Date.UTC(Number(iso[1]), Number(iso[2]) - 1, Number(iso[3]))
    : Date.UTC(parsed.getFullYear(), parsed.getMonth(), parsed.getDate());
  return (utc - epochMs(date1904)) / DAY_MS;
}

export type FillSeriesCell = number | string | boolean | null | undefined;

export interface FillSeriesWrite {
  readonly row: number;
  readonly column: number;
  readonly values: readonly (readonly number[])[];
}

export function planFillSeries(
  grid: readonly (readonly FillSeriesCell[])[],
  options: FillSeriesOptions,
  extent = 0
): FillSeriesWrite[] {
  const rows = grid.length;
  const columns = grid[0]?.length ?? 0;
  if (rows === 0 || columns === 0) return [];
  const byRows = options.direction === "rows";
  const lineCount = byRows ? rows : columns;
  const openEnded = rows === 1 && columns === 1 && options.stop !== null && !options.trend;
  const length = openEnded ? Math.max(1, extent) : byRows ? columns : rows;
  if (length < 2) return [];
  const writes: FillSeriesWrite[] = [];
  for (let line = 0; line < lineCount; line += 1) {
    const cellAt = (index: number): FillSeriesCell =>
      byRows ? grid[line]?.[index] : grid[index]?.[line];
    const seeds: number[] = [];
    for (let index = 0; index < length; index += 1) {
      const value = cellAt(index);
      if (typeof value !== "number" || !Number.isFinite(value)) break;
      seeds.push(value);
    }
    if (seeds.length === 0) continue;
    const values = fillSeriesLine(seeds, length, options);
    const keep = options.trend ? 0 : options.type === "autofill" ? seeds.length : 1;
    const tail = values.slice(keep);
    if (tail.length === 0) continue;
    writes.push({
      row: byRows ? line : keep,
      column: byRows ? keep : line,
      values: byRows ? [tail] : tail.map((value) => [value]),
    });
  }
  return writes;
}

export function applyFillSeries(api: SheetsApi, options: FillSeriesOptions): string | null {
  const ctx = getCtx(api);
  const block = primaryBlock(api);
  if (!ctx || !block) return "Hãy chọn ít nhất một ô chứa số bắt đầu.";
  const rowCount = block.endRow - block.startRow + 1;
  const colCount = block.endColumn - block.startColumn + 1;
  const grid = ctx.ws.getRange(block.startRow, block.startColumn, rowCount, colCount).getValues();
  const maxExtent =
    options.direction === "rows"
      ? Math.min(FILL_SERIES_OPEN_ENDED_LIMIT, ctx.ws.getMaxColumns() - block.startColumn)
      : Math.min(FILL_SERIES_OPEN_ENDED_LIMIT, ctx.ws.getMaxRows() - block.startRow);
  const writes = planFillSeries(grid as FillSeriesCell[][], options, maxExtent);
  if (writes.length === 0) {
    return "Không tìm thấy giá trị số bắt đầu hợp lệ để điền chuỗi (hoặc hãy chọn nhiều hơn 1 ô / nhập Giá trị dừng).";
  }
  for (const w of writes) {
    const rCount = w.values.length;
    const cCount = w.values[0]?.length ?? 0;
    if (rCount === 0 || cCount === 0) continue;
    ctx.ws
      .getRange(block.startRow + w.row, block.startColumn + w.column, rCount, cCount)
      .setValues(w.values.map((row) => [...row]));
  }
  return null;
}

/* -------------------------- Recalc wait helper ---------------------------- */

function mutateAndAwaitRecalc(api: SheetsApi, mutate: () => void): Promise<void> {
  const formula = api.getFormula();
  return new Promise((resolve) => {
    let settled = false;
    let timer: ReturnType<typeof setTimeout> | null = null;
    const finish = () => {
      if (settled) return;
      settled = true;
      try {
        disposable.dispose();
      } catch {
        // ignore
      }
      if (timer) clearTimeout(timer);
      resolve();
    };
    const disposable = formula.calculationEnd(finish);
    timer = setTimeout(finish, 1800);
    mutate();
    try {
      calculateNow(api);
    } catch {
      // ignore if formula engine auto-calculates
    }
  });
}

/* ------------------------------- Goal Seek -------------------------------- */

export interface GoalSeekResult {
  readonly found: boolean;
  readonly reached: number;
  readonly solution: number;
  readonly iterations: number;
}

const MAX_ITERATIONS = 100;
const MAX_CHANGE = 0.001;

export async function solveGoalSeek(
  api: SheetsApi,
  input: { readonly setCell: string; readonly toValue: number; readonly byCell: string }
): Promise<GoalSeekResult> {
  const ctx = getCtx(api);
  if (!ctx) throw new Error("Chưa có trang tính đang mở.");
  const limits = { maxRows: ctx.ws.getMaxRows(), maxColumns: ctx.ws.getMaxColumns() };
  const target = parseReference(input.setCell.toUpperCase(), limits);
  const changing = parseReference(input.byCell.toUpperCase(), limits);
  if (!target || target.startRow !== target.endRow || target.startColumn !== target.endColumn) {
    throw new Error("Ô mục tiêu phải là một ô đơn hợp lệ (ví dụ: B5).");
  }
  if (
    !changing ||
    changing.startRow !== changing.endRow ||
    changing.startColumn !== changing.endColumn
  ) {
    throw new Error("Ô thay đổi phải là một ô đơn hợp lệ (ví dụ: B2).");
  }

  const targetRange = ctx.ws.getRange(target.startRow, target.startColumn, 1, 1);
  const changingRange = ctx.ws.getRange(changing.startRow, changing.startColumn, 1, 1);
  if (!targetRange.getFormula()) {
    throw new Error("Ô mục tiêu phải chứa một công thức.");
  }
  const originalRaw = changingRange.getValue();
  if (changingRange.getFormula() || (originalRaw != null && originalRaw !== "" && typeof originalRaw !== "number")) {
    throw new Error("Ô thay đổi phải chứa giá trị số hoặc để trống (không được chứa công thức/chữ).");
  }
  const original = typeof originalRaw === "number" ? originalRaw : 0;
  const restore = () =>
    mutateAndAwaitRecalc(api, () =>
      originalRaw == null || originalRaw === ""
        ? changingRange.setValue({ v: null })
        : changingRange.setValue(original)
    );

  const evaluate = async (x: number): Promise<number> => {
    await mutateAndAwaitRecalc(api, () => changingRange.setValue(x));
    const value = targetRange.getValue();
    return typeof value === "number" ? value : Number.NaN;
  };

  try {
    let x0 = original;
    let f0 = await evaluate(x0);
    if (Number.isNaN(f0)) {
      throw new Error("Công thức tại ô mục tiêu không trả về giá trị số.");
    }
    if (Math.abs(f0 - input.toValue) <= MAX_CHANGE) {
      return { found: true, reached: f0, solution: x0, iterations: 1 };
    }
    let x1 = x0 + Math.max(Math.abs(x0) * 0.01, 1);
    let f1 = await evaluate(x1);
    let iterations = 2;
    while (iterations < MAX_ITERATIONS) {
      if (Math.abs(f1 - input.toValue) <= MAX_CHANGE) {
        return { found: true, reached: f1, solution: x1, iterations };
      }
      const slope = f1 - f0;
      if (slope === 0 || !Number.isFinite(slope)) break;
      const next = x1 - ((f1 - input.toValue) * (x1 - x0)) / slope;
      if (!Number.isFinite(next)) break;
      x0 = x1;
      f0 = f1;
      x1 = next;
      f1 = await evaluate(x1);
      iterations += 1;
    }
    if (Math.abs(f1 - input.toValue) <= MAX_CHANGE) {
      return { found: true, reached: f1, solution: x1, iterations };
    }
    await restore();
    return { found: false, reached: f1, solution: x1, iterations };
  } catch (error) {
    await restore();
    throw error;
  }
}

/* ------------------------------- Data Table ------------------------------- */

export const MAX_DATA_TABLE_CELLS = 2000;
export type DataTableKind = "column" | "row" | "grid";
export type DataTablePlanError =
  | "noInputCell"
  | "sameInputCell"
  | "badShape"
  | "inputInsideTable"
  | "tooManyCells";

export interface CellCoord {
  readonly row: number;
  readonly column: number;
}

export interface RangeBounds {
  readonly startRow: number;
  readonly endRow: number;
  readonly startColumn: number;
  readonly endColumn: number;
}

export interface DataTablePlan {
  readonly kind: DataTableKind;
  readonly formulaCell: CellCoord;
  readonly rowValueCells: readonly CellCoord[];
  readonly columnValueCells: readonly CellCoord[];
  readonly resultStart: CellCoord;
  readonly resultRows: number;
  readonly resultColumns: number;
}

const inside = (bounds: RangeBounds, cell: CellCoord) =>
  cell.row >= bounds.startRow &&
  cell.row <= bounds.endRow &&
  cell.column >= bounds.startColumn &&
  cell.column <= bounds.endColumn;

export function planDataTable(
  bounds: RangeBounds,
  rowInput: CellCoord | null,
  columnInput: CellCoord | null
): DataTablePlan | DataTablePlanError {
  if (!rowInput && !columnInput) return "noInputCell";
  if (rowInput && columnInput && rowInput.row === columnInput.row && rowInput.column === columnInput.column) {
    return "sameInputCell";
  }
  for (const input of [rowInput, columnInput]) {
    if (input && inside(bounds, input)) return "inputInsideTable";
  }
  const rows = bounds.endRow - bounds.startRow + 1;
  const columns = bounds.endColumn - bounds.startColumn + 1;

  let plan: DataTablePlan;
  if (rowInput && columnInput) {
    if (rows < 2 || columns < 2) return "badShape";
    plan = {
      kind: "grid",
      formulaCell: { row: bounds.startRow, column: bounds.startColumn },
      rowValueCells: Array.from({ length: columns - 1 }, (_, i) => ({
        row: bounds.startRow,
        column: bounds.startColumn + 1 + i,
      })),
      columnValueCells: Array.from({ length: rows - 1 }, (_, i) => ({
        row: bounds.startRow + 1 + i,
        column: bounds.startColumn,
      })),
      resultStart: { row: bounds.startRow + 1, column: bounds.startColumn + 1 },
      resultRows: rows - 1,
      resultColumns: columns - 1,
    };
  } else if (columnInput) {
    if (rows < 2 || columns !== 2) return "badShape";
    plan = {
      kind: "column",
      formulaCell: { row: bounds.startRow, column: bounds.endColumn },
      rowValueCells: [],
      columnValueCells: Array.from({ length: rows - 1 }, (_, i) => ({
        row: bounds.startRow + 1 + i,
        column: bounds.startColumn,
      })),
      resultStart: { row: bounds.startRow + 1, column: bounds.endColumn },
      resultRows: rows - 1,
      resultColumns: 1,
    };
  } else if (rowInput) {
    if (columns < 2 || rows !== 2) return "badShape";
    plan = {
      kind: "row",
      formulaCell: { row: bounds.endRow, column: bounds.startColumn },
      rowValueCells: Array.from({ length: columns - 1 }, (_, i) => ({
        row: bounds.startRow,
        column: bounds.startColumn + 1 + i,
      })),
      columnValueCells: [],
      resultStart: { row: bounds.endRow, column: bounds.startColumn + 1 },
      resultRows: 1,
      resultColumns: columns - 1,
    };
  } else {
    return "noInputCell";
  }

  if (plan.resultRows * plan.resultColumns > MAX_DATA_TABLE_CELLS) return "tooManyCells";
  return plan;
}

export interface DataTableInput {
  readonly tableRange: string;
  readonly rowInputCell: string | null;
  readonly columnInputCell: string | null;
  readonly onProgress?: (done: number, total: number) => void;
}

export interface DataTableOutcome {
  readonly kind: DataTableKind;
  readonly cells: number;
}

const DATA_TABLE_ERRORS: Record<DataTablePlanError, string> = {
  noInputCell: "Hãy nhập ít nhất một ô đầu vào (theo hàng hoặc theo cột).",
  sameInputCell: "Ô đầu vào hàng và cột không được trùng nhau.",
  inputInsideTable: "Ô đầu vào phải nằm bên ngoài vùng Bảng dữ liệu.",
  tooManyCells: `Bảng dữ liệu vượt quá giới hạn ${MAX_DATA_TABLE_CELLS} ô kết quả.`,
  badShape: "Cấu trúc vùng bảng không hợp lệ (1 biến cần 2 cột hoặc 2 hàng; 2 biến cần tối thiểu 2×2).",
};

export async function applyDataTable(
  api: SheetsApi,
  input: DataTableInput
): Promise<DataTableOutcome> {
  const ctx = getCtx(api);
  if (!ctx) throw new Error("Chưa có trang tính đang mở.");
  const limits = { maxRows: ctx.ws.getMaxRows(), maxColumns: ctx.ws.getMaxColumns() };
  const bounds = parseReference(input.tableRange.trim().toUpperCase(), limits);
  if (!bounds) throw new Error("Vùng bảng không hợp lệ (ví dụ: B4:D8).");

  let rowInput: CellCoord | null = null;
  let columnInput: CellCoord | null = null;
  if (input.rowInputCell?.trim()) {
    const p = parseReference(input.rowInputCell.trim().toUpperCase(), limits);
    if (!p || p.startRow !== p.endRow || p.startColumn !== p.endColumn) {
      throw new Error("Ô đầu vào hàng không hợp lệ.");
    }
    rowInput = { row: p.startRow, column: p.startColumn };
  }
  if (input.columnInputCell?.trim()) {
    const p = parseReference(input.columnInputCell.trim().toUpperCase(), limits);
    if (!p || p.startRow !== p.endRow || p.startColumn !== p.endColumn) {
      throw new Error("Ô đầu vào cột không hợp lệ.");
    }
    columnInput = { row: p.startRow, column: p.startColumn };
  }

  const plan = planDataTable(bounds, rowInput, columnInput);
  if (typeof plan === "string") throw new Error(DATA_TABLE_ERRORS[plan]);

  const formulaRange = ctx.ws.getRange(plan.formulaCell.row, plan.formulaCell.column, 1, 1);
  if (!formulaRange.getFormula()) {
    throw new Error("Ô góc chứa công thức phải là một công thức.");
  }

  const inputRanges: ReturnType<typeof ctx.ws.getRange>[] = [];
  if (rowInput) inputRanges.push(ctx.ws.getRange(rowInput.row, rowInput.column, 1, 1));
  if (columnInput) inputRanges.push(ctx.ws.getRange(columnInput.row, columnInput.column, 1, 1));

  const originals: (number | null)[] = [];
  for (const r of inputRanges) {
    const raw = r.getValue();
    if (r.getFormula() || (raw != null && raw !== "" && typeof raw !== "number")) {
      throw new Error("Ô đầu vào phải là số hoặc để trống.");
    }
    originals.push(typeof raw === "number" ? raw : null);
  }

  const readNumbers = (cells: readonly CellCoord[]): number[] => {
    const out: number[] = [];
    for (const c of cells) {
      const raw = ctx.ws.getRange(c.row, c.column, 1, 1).getValue();
      if (typeof raw !== "number") {
        throw new Error("Các giá trị thay thế ở biên bảng phải là số.");
      }
      out.push(raw);
    }
    return out;
  };

  const rowValues = readNumbers(plan.rowValueCells);
  const columnValues = readNumbers(plan.columnValueCells);
  const total = plan.resultRows * plan.resultColumns;
  const results: DedupeValue[][] = [];
  let done = 0;

  const restoreInputs = async () => {
    for (let i = 0; i < inputRanges.length; i++) {
      const orig = originals[i] ?? null;
      await mutateAndAwaitRecalc(api, () =>
        orig === null ? inputRanges[i]!.setValue({ v: null }) : inputRanges[i]!.setValue(orig)
      );
    }
  };

  try {
    const readFormula = (): DedupeValue => {
      const v = formulaRange.getValue();
      return typeof v === "number" || typeof v === "string" || typeof v === "boolean" ? v : null;
    };
    if (plan.kind === "grid") {
      const rIn = inputRanges[0]!;
      const cIn = inputRanges[1]!;
      for (const cv of columnValues) {
        const row: DedupeValue[] = [];
        await mutateAndAwaitRecalc(api, () => cIn.setValue(cv));
        for (const rv of rowValues) {
          await mutateAndAwaitRecalc(api, () => rIn.setValue(rv));
          row.push(readFormula());
          done += 1;
          input.onProgress?.(done, total);
        }
        results.push(row);
      }
    } else {
      const axisRange = inputRanges[0]!;
      const vals = plan.kind === "column" ? columnValues : rowValues;
      const evaluated: DedupeValue[] = [];
      for (const v of vals) {
        await mutateAndAwaitRecalc(api, () => axisRange.setValue(v));
        evaluated.push(readFormula());
        done += 1;
        input.onProgress?.(done, total);
      }
      results.push(...(plan.kind === "column" ? evaluated.map((v) => [v]) : [evaluated]));
    }

    const target = ctx.ws.getRange(
      plan.resultStart.row,
      plan.resultStart.column,
      plan.resultRows,
      plan.resultColumns
    );
    target.setValues(results.map((row) => row.map((v) => ({ v }))));
    return { kind: plan.kind, cells: total };
  } finally {
    await restoreInputs();
  }
}

/* -------------------------------- Subtotal -------------------------------- */

export interface SubtotalField {
  readonly colIndex: number;
  readonly label: string;
}

export interface SubtotalConfig {
  readonly groupCol: number;
  readonly valueCol: number;
  readonly agg: "sum" | "count" | "average";
}

export function readSelectionHeaderFields(api: SheetsApi): SubtotalField[] {
  const ctx = getCtx(api);
  const block = primaryBlock(api);
  if (!ctx || !block) return [];
  const colCount = block.endColumn - block.startColumn + 1;
  const headerVals = ctx.ws.getRange(block.startRow, block.startColumn, 1, colCount).getValues()[0] ?? [];
  return headerVals.map((val, i) => ({
    colIndex: i,
    label: val != null && String(val).trim() !== "" ? String(val) : `Cột ${columnLabel(block.startColumn + i)}`,
  }));
}

const SUBTOTAL_CODE: Record<SubtotalConfig["agg"], number> = {
  sum: 9,
  count: 3,
  average: 1,
};

const SUBTOTAL_LABEL: Record<SubtotalConfig["agg"], string> = {
  sum: "Tổng",
  count: "Đếm",
  average: "TB",
};

export function applySubtotals(api: SheetsApi, config: SubtotalConfig): string | null {
  const ctx = getCtx(api);
  const block = primaryBlock(api);
  if (!ctx || !block) return "Hãy chọn bảng dữ liệu (có hàng tiêu đề ở trên cùng).";
  const rowCount = block.endRow - block.startRow + 1;
  const colCount = block.endColumn - block.startColumn + 1;
  if (rowCount < 2) return "Bảng dữ liệu cần ít nhất 1 hàng tiêu đề và 1 hàng dữ liệu.";

  const dataRows = ctx.ws
    .getRange(block.startRow + 1, block.startColumn, rowCount - 1, colCount)
    .getValues();

  const fnCode = SUBTOTAL_CODE[config.agg];
  const fnLabel = SUBTOTAL_LABEL[config.agg];
  const valueColLetter = columnLabel(block.startColumn + config.valueCol);

  // Build new output rows with live SUBTOTAL formulas inserted at each group boundary
  const outRows: Array<{ values: unknown[]; formula?: { col: number; f: string }; bold?: boolean }> = [];
  let groupStartOffset = 0;
  let outputRowCursor = block.startRow + 2; // 1-based Excel row for first data row
  let groupStartExcelRow = outputRowCursor;

  const pushGroupSubtotal = (groupKey: string, endExcelRow: number) => {
    const rowVals = Array.from({ length: colCount }, () => null as unknown);
    rowVals[config.groupCol] = `${fnLabel} (${groupKey})`;
    outRows.push({
      values: rowVals,
      formula: {
        col: config.valueCol,
        f: `=SUBTOTAL(${fnCode},${valueColLetter}${groupStartExcelRow}:${valueColLetter}${endExcelRow})`,
      },
      bold: true,
    });
    outputRowCursor += 1;
  };

  for (let i = 0; i < dataRows.length; i++) {
    const row = dataRows[i]!;
    const key = String(row[config.groupCol] ?? "");
    if (i > groupStartOffset) {
      const prevKey = String(dataRows[i - 1]?.[config.groupCol] ?? "");
      if (key !== prevKey) {
        pushGroupSubtotal(prevKey, outputRowCursor - 1);
        groupStartOffset = i;
        groupStartExcelRow = outputRowCursor;
      }
    }
    outRows.push({ values: [...row] });
    outputRowCursor += 1;
  }
  const lastKey = String(dataRows[dataRows.length - 1]?.[config.groupCol] ?? "");
  pushGroupSubtotal(lastKey, outputRowCursor - 1);

  // Grand total row
  const grandVals = Array.from({ length: colCount }, () => null as unknown);
  grandVals[config.groupCol] = `${fnLabel} cộng toàn bảng`;
  outRows.push({
    values: grandVals,
    formula: {
      col: config.valueCol,
      f: `=SUBTOTAL(${fnCode},${valueColLetter}${block.startRow + 2}:${valueColLetter}${outputRowCursor - 1})`,
    },
    bold: true,
  });

  const targetStartRow = block.startRow + 1;
  ctx.ws
    .getRange(targetStartRow, block.startColumn, outRows.length, colCount)
    .setValues(
      outRows.map((r) =>
        r.values.map((v) => ({ v: v === undefined ? null : (v as DedupeValue) }))
      )
    );

  outRows.forEach((r, idx) => {
    const absRow = targetStartRow + idx;
    if (r.formula) {
      ctx.ws.getRange(absRow, block.startColumn + r.formula.col).setFormula(r.formula.f);
    }
    if (r.bold) {
      ctx.ws.getRange(absRow, block.startColumn, 1, colCount).setFontWeight("bold");
    }
  });
  return null;
}

/* ------------------------------ Consolidate ------------------------------- */

export type ConsolidateFn = "sum" | "count" | "average" | "max" | "min";

export interface ConsolidateConfig {
  readonly fn: ConsolidateFn;
  readonly references: readonly string[];
  readonly leftLabels: boolean;
}

export interface ConsolidateArea {
  readonly sheetName: string;
  readonly startRow: number;
  readonly startColumn: number;
  readonly rows: number;
  readonly columns: number;
}

const REFERENCE_PATTERN =
  /^(?:('(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!)?(\$?[A-Za-z]{1,3}\$?[0-9]+(?::\$?[A-Za-z]{1,3}\$?[0-9]+)?)$/;

export function parseConsolidateReference(
  text: string
): { sheetName: string | null; range: RangeBounds } | null {
  const match = REFERENCE_PATTERN.exec(text.trim());
  if (!match) return null;
  const qualifier = match[1];
  const sheetName =
    qualifier === undefined
      ? null
      : qualifier.startsWith("'")
        ? qualifier.slice(1, -1).replaceAll("''", "'")
        : qualifier;
  const range = parseReference((match[2] ?? "").toUpperCase().replaceAll("$", ""));
  if (!range) return null;
  return { sheetName, range };
}

export function isValidConsolidateReference(text: string): boolean {
  return parseConsolidateReference(text) !== null;
}

function sheetPrefix(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? `${name}!` : `'${name.replaceAll("'", "''")}'!`;
}

function cellRef(area: ConsolidateArea, row: number, column: number): string {
  return `${sheetPrefix(area.sheetName)}${columnLabel(area.startColumn + column)}${area.startRow + row + 1}`;
}

function columnRangeRef(area: ConsolidateArea, column: number, absolute: boolean): string {
  const letter = (absolute ? "$" : "") + columnLabel(area.startColumn + column);
  const first = `${letter}${absolute ? "$" : ""}${area.startRow + 1}`;
  const last = `${letter}${absolute ? "$" : ""}${area.startRow + area.rows}`;
  return `${sheetPrefix(area.sheetName)}${first}:${last}`;
}

const POSITION_FN: Record<ConsolidateFn, string> = {
  sum: "SUM",
  count: "COUNTA",
  average: "AVERAGE",
  max: "MAX",
  min: "MIN",
};

export interface OutputCell {
  readonly v?: string | null;
  readonly f?: string;
}

export function buildPositionMatrix(
  fn: ConsolidateFn,
  areas: readonly ConsolidateArea[]
): OutputCell[][] {
  const rows = Math.max(...areas.map((area) => area.rows));
  const columns = Math.max(...areas.map((area) => area.columns));
  const matrix: OutputCell[][] = [];
  for (let row = 0; row < rows; row += 1) {
    const line: OutputCell[] = [];
    for (let column = 0; column < columns; column += 1) {
      const refs = areas
        .filter((area) => row < area.rows && column < area.columns)
        .map((area) => cellRef(area, row, column));
      line.push(refs.length === 0 ? { v: null } : { f: `=${POSITION_FN[fn]}(${refs.join(",")})` });
    }
    matrix.push(line);
  }
  return matrix;
}

export function buildLabelMatrix(
  fn: ConsolidateFn,
  areas: readonly ConsolidateArea[],
  areaLabels: readonly (readonly string[])[],
  target: { row: number; column: number }
): OutputCell[][] | string {
  if (fn === "max" || fn === "min") {
    return "Chế độ gộp theo nhãn cột trái chỉ hỗ trợ SUM, COUNT hoặc AVERAGE.";
  }
  if (areas.some((area) => area.columns < 2)) {
    return "Mỗi vùng nguồn cần ít nhất 2 cột khi gộp theo nhãn cột trái.";
  }
  const labels: string[] = [];
  const seen = new Set<string>();
  for (const list of areaLabels) {
    for (const label of list) {
      if (label === "" || seen.has(label)) continue;
      seen.add(label);
      labels.push(label);
    }
  }
  if (labels.length === 0) return "Không tìm thấy nhãn nào ở cột đầu tiên của vùng nguồn.";
  const valueColumns = Math.max(...areas.map((area) => area.columns)) - 1;
  const matrix: OutputCell[][] = [];
  labels.forEach((label, index) => {
    const criteria = `$${columnLabel(target.column)}${target.row + index + 1}`;
    const line: OutputCell[] = [{ v: label }];
    for (let column = 0; column < valueColumns; column += 1) {
      const parts = areas
        .map((area, areaIndex) => ({
          area,
          hasLabel: areaLabels[areaIndex]?.includes(label) ?? false,
        }))
        .filter(({ area, hasLabel }) => hasLabel && column + 1 < area.columns)
        .map(({ area }) => ({
          labelRange: columnRangeRef(area, 0, true),
          valueRange: columnRangeRef(area, column + 1, false),
        }));
      if (parts.length === 0) {
        line.push({ v: null });
        continue;
      }
      const sumIfs = parts.map((p) => `SUMIF(${p.labelRange},${criteria},${p.valueRange})`);
      const countIfs = parts.map((p) => `COUNTIF(${p.labelRange},${criteria})`);
      const formula =
        fn === "sum"
          ? sumIfs.join("+")
          : fn === "count"
            ? countIfs.join("+")
            : `(${sumIfs.join("+")})/(${countIfs.join("+")})`;
      line.push({ f: `=${formula}` });
    }
    matrix.push(line);
  });
  return matrix;
}

export function targetOverlapsSource(
  areas: readonly ConsolidateArea[],
  activeSheetName: string,
  target: { row: number; column: number; rows: number; columns: number }
): boolean {
  return areas.some(
    (area) =>
      area.sheetName === activeSheetName &&
      target.row < area.startRow + area.rows &&
      area.startRow < target.row + target.rows &&
      target.column < area.startColumn + area.columns &&
      area.startColumn < target.column + target.columns
  );
}

export function applyConsolidate(api: SheetsApi, config: ConsolidateConfig): string | null {
  const ctx = getCtx(api);
  const activeCell = ctx?.ws.getActiveCell();
  if (!ctx || !activeCell) return "Hãy chọn ô đích để đặt kết quả hợp nhất.";
  if (config.references.length === 0) return "Hãy thêm ít nhất một vùng tham chiếu nguồn.";

  const activeSheetName = ctx.ws.getSheetName();
  const sheetsByName = new Map(ctx.wb.getSheets().map((s) => [s.getSheetName().toLowerCase(), s]));
  const areas: ConsolidateArea[] = [];
  const areaLabels: string[][] = [];

  for (const raw of config.references) {
    const parsed = parseConsolidateReference(raw);
    if (!parsed) return `Tham chiếu không hợp lệ: "${raw}".`;
    const sheetName = parsed.sheetName ?? activeSheetName;
    const sheet = sheetsByName.get(sheetName.toLowerCase());
    if (!sheet) return `Không tìm thấy trang tính "${sheetName}".`;
    const rows = parsed.range.endRow - parsed.range.startRow + 1;
    const columns = parsed.range.endColumn - parsed.range.startColumn + 1;
    areas.push({
      sheetName: sheet.getSheetName(),
      startRow: parsed.range.startRow,
      startColumn: parsed.range.startColumn,
      rows,
      columns,
    });
    if (config.leftLabels) {
      const colVals = sheet
        .getRange(parsed.range.startRow, parsed.range.startColumn, rows, 1)
        .getValues();
      areaLabels.push(colVals.map((r) => String(r[0] ?? "").trim()));
    }
  }

  const target = { row: activeCell.getRow(), column: activeCell.getColumn() };
  const matrix = config.leftLabels
    ? buildLabelMatrix(config.fn, areas, areaLabels, target)
    : buildPositionMatrix(config.fn, areas);
  if (typeof matrix === "string") return matrix;

  const outRows = matrix.length;
  const outCols = matrix[0]?.length ?? 0;
  if (
    targetOverlapsSource(areas, activeSheetName, {
      row: target.row,
      column: target.column,
      rows: outRows,
      columns: outCols,
    })
  ) {
    return "Vùng đích không được chồng lấn lên vùng nguồn.";
  }

  for (let r = 0; r < outRows; r++) {
    const line = matrix[r]!;
    for (let c = 0; c < line.length; c++) {
      const cell = line[c]!;
      const range = ctx.ws.getRange(target.row + r, target.column + c);
      if (cell.f) range.setFormula(cell.f);
      else range.setValue({ v: cell.v ?? null });
    }
  }
  return null;
}
