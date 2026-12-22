/// Formula auditing, function catalog, argument parsing, and Defined Names CRUD
/// ported from GenOffice Sheets (Apache-2.0, zero AI, 100% offline).

import type { Univer } from "@univerjs/core";
import { FunctionType, type IFunctionInfo } from "@univerjs/engine-formula";
import { IDescriptionService } from "@univerjs/sheets-formula";
import { FUNCTION_CATEGORIES, columnIndex, columnLabel } from "@/modules/xlsx/ribbon/ribbonUtils";
import { getCtx, type SheetsApi } from "@/modules/xlsx/ribbon/sheetCommands";

/* ------------------------ Formula reference parsing ----------------------- */

export const FORMULA_REFERENCE_PATTERN = new RegExp(
  "(^|[^\\p{L}\\p{N}_.$'!:])" +
    "(?:('(?:[^']|'')+'|[\\p{L}_][\\p{L}\\p{N}_.]*)!)?" +
    "(\\$?[A-Z]{1,3}\\$?[0-9]+(?::\\$?[A-Z]{1,3}\\$?[0-9]+)?" +
    "|\\$?[A-Z]{1,3}:\\$?[A-Z]{1,3}" +
    "|\\$?[0-9]+:\\$?[0-9]+)" +
    "(?![0-9\\p{L}_(])",
  "gu"
);

export interface ParsedToken {
  readonly startRow: number | null;
  readonly endRow: number | null;
  readonly startColumn: number | null;
  readonly endColumn: number | null;
}

export interface FormulaReference {
  readonly qualifier: string | undefined;
  readonly token: ParsedToken;
}

export function qualifierMatches(qualifier: string, sheetName: string): boolean {
  const unquoted = qualifier.startsWith("'")
    ? qualifier.slice(1, -1).replaceAll("''", "'")
    : qualifier;
  return unquoted.toLowerCase() === sheetName.toLowerCase();
}

function parseReferenceToken(token: string): ParsedToken | null {
  const wholeColumn = /^\$?([A-Z]{1,3}):\$?([A-Z]{1,3})$/.exec(token);
  if (wholeColumn) {
    const start = columnIndex(wholeColumn[1] ?? "A");
    const end = columnIndex(wholeColumn[2] ?? "A");
    return {
      startRow: null,
      endRow: null,
      startColumn: Math.min(start, end),
      endColumn: Math.max(start, end),
    };
  }
  const wholeRow = /^\$?([0-9]+):\$?([0-9]+)$/.exec(token);
  if (wholeRow) {
    const start = Number(wholeRow[1]) - 1;
    const end = Number(wholeRow[2]) - 1;
    return {
      startRow: Math.min(start, end),
      endRow: Math.max(start, end),
      startColumn: null,
      endColumn: null,
    };
  }
  const cells = token.split(":").map((part) => /^\$?([A-Z]{1,3})\$?([0-9]+)$/.exec(part));
  if (cells.some((cell) => cell === null)) return null;
  const rows = cells.map((cell) => Number(cell?.[2]) - 1);
  const columns = cells.map((cell) => columnIndex(cell?.[1] ?? "A"));
  return {
    startRow: Math.min(...rows),
    endRow: Math.max(...rows),
    startColumn: Math.min(...columns),
    endColumn: Math.max(...columns),
  };
}

export function parseFormulaReferences(formula: string): FormulaReference[] {
  const references: FormulaReference[] = [];
  const segments = formula.split('"');
  for (let index = 0; index < segments.length; index += 2) {
    for (const match of (segments[index] ?? "").matchAll(FORMULA_REFERENCE_PATTERN)) {
      const token = parseReferenceToken(match[3] ?? "");
      if (token) references.push({ qualifier: match[2], token });
    }
  }
  return references;
}

/* --------------------- Precedents & Dependents audit ---------------------- */

export interface CellArea {
  readonly startRow: number;
  readonly endRow: number;
  readonly startColumn: number;
  readonly endColumn: number;
}

export interface CellPoint {
  readonly row: number;
  readonly column: number;
}

export interface SheetBounds {
  readonly lastRow: number;
  readonly lastColumn: number;
  readonly maxRows: number;
  readonly maxColumns: number;
}

export interface PrecedentResult {
  readonly areas: CellArea[];
  readonly offSheet: number;
}

export function collectPrecedents(
  formula: string,
  sheetName: string,
  bounds: SheetBounds
): PrecedentResult {
  const areas: CellArea[] = [];
  const seen = new Set<string>();
  let offSheet = 0;
  for (const reference of parseFormulaReferences(formula)) {
    if (reference.qualifier !== undefined && !qualifierMatches(reference.qualifier, sheetName)) {
      offSheet += 1;
      continue;
    }
    const area: CellArea = {
      startRow: Math.max(reference.token.startRow ?? 0, 0),
      endRow: Math.min(reference.token.endRow ?? Math.max(bounds.lastRow, 0), bounds.maxRows - 1),
      startColumn: Math.max(reference.token.startColumn ?? 0, 0),
      endColumn: Math.min(
        reference.token.endColumn ?? Math.max(bounds.lastColumn, 0),
        bounds.maxColumns - 1
      ),
    };
    if (area.endRow < area.startRow || area.endColumn < area.startColumn) continue;
    const key = `${area.startRow}:${area.startColumn}:${area.endRow}:${area.endColumn}`;
    if (seen.has(key)) continue;
    seen.add(key);
    areas.push(area);
  }
  return { areas, offSheet };
}

type CellDataMatrix = Record<
  number,
  | Record<
      number,
      | {
          readonly f?: unknown;
        }
      | null
      | undefined
    >
  | null
  | undefined
>;

export interface DependentsSource {
  readonly sheets: Record<
    string,
    | {
        readonly name?: string | undefined;
        readonly cellData?: CellDataMatrix | undefined;
      }
    | undefined
  >;
}

export interface DependentResult {
  readonly cells: CellPoint[];
  readonly offSheet: number;
}

function formulaReadsCell(
  formula: string,
  onActiveSheet: boolean,
  activeSheetName: string,
  target: CellPoint
): boolean {
  for (const reference of parseFormulaReferences(formula)) {
    const targetsActiveSheet =
      reference.qualifier === undefined
        ? onActiveSheet
        : qualifierMatches(reference.qualifier, activeSheetName);
    if (!targetsActiveSheet) continue;
    const { token } = reference;
    if (
      (token.startRow ?? 0) <= target.row &&
      target.row <= (token.endRow ?? Number.MAX_SAFE_INTEGER) &&
      (token.startColumn ?? 0) <= target.column &&
      target.column <= (token.endColumn ?? Number.MAX_SAFE_INTEGER)
    ) {
      return true;
    }
  }
  return false;
}

export function collectDependents(
  source: DependentsSource,
  activeSheetName: string,
  target: CellPoint
): DependentResult {
  const cells: CellPoint[] = [];
  let offSheet = 0;
  for (const sheet of Object.values(source.sheets)) {
    if (!sheet?.cellData) continue;
    const onActiveSheet = sheet.name === activeSheetName;
    for (const [rowKey, rowCells] of Object.entries(sheet.cellData)) {
      for (const [columnKey, cell] of Object.entries(rowCells ?? {})) {
        const formula = cell?.f;
        if (typeof formula !== "string" || !formula.startsWith("=")) continue;
        const row = Number(rowKey);
        const column = Number(columnKey);
        if (onActiveSheet && row === target.row && column === target.column) continue;
        if (!formulaReadsCell(formula, onActiveSheet, activeSheetName, target)) continue;
        if (onActiveSheet) cells.push({ row, column });
        else offSheet += 1;
      }
    }
  }
  return { cells, offSheet };
}

/* -------------------------- Trace arrow overlays -------------------------- */

export interface TraceArrow {
  readonly from: CellPoint;
  readonly to: CellPoint;
}

export interface TraceDisposable {
  dispose(): void;
}

const ARROW_COLOR = "#1f5aa8";

function axisCenters(
  start: number,
  end: number,
  sizeOf: (index: number) => number
): { total: number; at: (index: number) => number } {
  const offsets = new Map<number, number>();
  let total = 0;
  for (let index = start; index <= end; index += 1) {
    const size = Math.max(sizeOf(index), 1);
    offsets.set(index, total + size / 2);
    total += size;
  }
  return { total, at: (index) => offsets.get(index) ?? 0 };
}

function ArrowGlyph({
  width,
  height,
  x1,
  y1,
  x2,
  y2,
}: {
  readonly width: number;
  readonly height: number;
  readonly x1: number;
  readonly y1: number;
  readonly x2: number;
  readonly y2: number;
}) {
  const length = Math.hypot(x2 - x1, y2 - y1) || 1;
  const ux = (x2 - x1) / length;
  const uy = (y2 - y1) / length;
  const head = Math.min(9, length / 2);
  const half = head * 0.42;
  const baseX = x2 - ux * head;
  const baseY = y2 - uy * head;
  return (
    <svg
      className="trace-arrow-layer"
      viewBox={`0 0 ${width} ${height}`}
      preserveAspectRatio="none"
      aria-hidden="true"
    >
      <circle cx={x1} cy={y1} r={3} fill={ARROW_COLOR} />
      <line x1={x1} y1={y1} x2={baseX} y2={baseY} stroke={ARROW_COLOR} strokeWidth={1.5} />
      <polygon
        fill={ARROW_COLOR}
        points={
          `${x2},${y2} ` +
          `${baseX - uy * half},${baseY + ux * half} ` +
          `${baseX + uy * half},${baseY - ux * half}`
        }
      />
    </svg>
  );
}

type UniverWorksheet = NonNullable<ReturnType<NonNullable<ReturnType<SheetsApi["getActiveWorkbook"]>>["getActiveSheet"]>>;

export function installTraceArrows(
  api: SheetsApi,
  worksheet: UniverWorksheet,
  arrows: readonly TraceArrow[],
  highlights: readonly CellArea[],
  idPrefix: string
): TraceDisposable[] {
  const disposables: TraceDisposable[] = [];
  try {
    highlights.forEach((area, index) => {
      const key = `${idPrefix}-box-${index}`;
      disposables.push(
        api.registerComponent(key, () => <div className="trace-precedent-box" />)
      );
      const floating = worksheet.addFloatDomToRange(
        worksheet.getRange(
          area.startRow,
          area.startColumn,
          area.endRow - area.startRow + 1,
          area.endColumn - area.startColumn + 1
        ),
        { componentKey: key, allowTransform: false, eventPassThrough: true },
        {},
        key
      );
      if (floating) disposables.push(floating);
    });

    arrows.forEach((arrow, index) => {
      if (arrow.from.row === arrow.to.row && arrow.from.column === arrow.to.column) return;
      const box = {
        startRow: Math.min(arrow.from.row, arrow.to.row),
        endRow: Math.max(arrow.from.row, arrow.to.row),
        startColumn: Math.min(arrow.from.column, arrow.to.column),
        endColumn: Math.max(arrow.from.column, arrow.to.column),
      };
      const centerX = axisCenters(box.startColumn, box.endColumn, (i) =>
        worksheet.getColumnWidth(i)
      );
      const centerY = axisCenters(box.startRow, box.endRow, (i) => worksheet.getRowHeight(i));
      const geometry = {
        width: centerX.total,
        height: centerY.total,
        x1: centerX.at(arrow.from.column),
        y1: centerY.at(arrow.from.row),
        x2: centerX.at(arrow.to.column),
        y2: centerY.at(arrow.to.row),
      };
      const key = `${idPrefix}-arrow-${index}`;
      disposables.push(api.registerComponent(key, () => <ArrowGlyph {...geometry} />));
      const floating = worksheet.addFloatDomToRange(
        worksheet.getRange(
          box.startRow,
          box.startColumn,
          box.endRow - box.startRow + 1,
          box.endColumn - box.startColumn + 1
        ),
        { componentKey: key, allowTransform: false, eventPassThrough: true },
        {},
        key
      );
      if (floating) disposables.push(floating);
    });
  } catch {
    // Gracefully degrade if float-DOM overlay is unavailable in this runtime
  }
  return disposables;
}

export function tracePrecedentsAction(api: SheetsApi): {
  disposables: TraceDisposable[];
  message: string;
} {
  const ctx = getCtx(api);
  const cell = ctx?.ws.getActiveCell();
  if (!ctx || !cell) {
    return { disposables: [], message: "Chưa chọn ô nào để dò tiền nhiệm." };
  }
  const formula = cell.getFormula();
  if (!formula || !formula.startsWith("=")) {
    return { disposables: [], message: "Dò ô tiền nhiệm: ô hiện hoạt không có công thức." };
  }
  const sheetName = ctx.ws.getSheetName();
  const { areas, offSheet } = collectPrecedents(formula, sheetName, {
    lastRow: Math.max(0, ctx.ws.getLastRow()),
    lastColumn: Math.max(0, ctx.ws.getLastColumn()),
    maxRows: ctx.ws.getMaxRows(),
    maxColumns: ctx.ws.getMaxColumns(),
  });
  if (areas.length === 0) {
    const note =
      offSheet > 0 ? ` (${offSheet} tham chiếu ở trang tính khác không được vẽ.)` : "";
    return {
      disposables: [],
      message: `Dò ô tiền nhiệm: không tìm thấy tham chiếu cùng trang${note}`,
    };
  }
  const to: CellPoint = { row: cell.getRow(), column: cell.getColumn() };
  const arrows: TraceArrow[] = areas.map((area) => ({
    from: { row: area.startRow, column: area.startColumn },
    to,
  }));
  const disposables = installTraceArrows(
    api,
    ctx.ws,
    arrows,
    areas,
    `vn-trace-p-${Date.now().toString(36)}`
  );
  const note =
    offSheet > 0 ? ` (${offSheet} tham chiếu ở trang tính khác không được vẽ.)` : "";
  return {
    disposables,
    message: `Đã dò ${areas.length} vùng tiền nhiệm${note}`,
  };
}

export function traceDependentsAction(api: SheetsApi): {
  disposables: TraceDisposable[];
  message: string;
} {
  const ctx = getCtx(api);
  const cell = ctx?.ws.getActiveCell();
  if (!ctx || !cell) {
    return { disposables: [], message: "Chưa chọn ô nào để dò phụ thuộc." };
  }
  const snapshot = ctx.wb.save() as unknown as DependentsSource;
  const activeSheetName = ctx.ws.getSheetName();
  const target: CellPoint = { row: cell.getRow(), column: cell.getColumn() };
  const { cells, offSheet } = collectDependents(snapshot, activeSheetName, target);
  if (cells.length === 0) {
    const note =
      offSheet > 0 ? ` (${offSheet} ô phụ thuộc ở trang tính khác không được vẽ.)` : "";
    return {
      disposables: [],
      message: `Dò ô phụ thuộc: không có công thức nào đọc ô ${cell.getA1Notation()}${note}`,
    };
  }
  const arrows: TraceArrow[] = cells.map((dep) => ({ from: target, to: dep }));
  const highlights: CellArea[] = cells.map((dep) => ({
    startRow: dep.row,
    endRow: dep.row,
    startColumn: dep.column,
    endColumn: dep.column,
  }));
  const disposables = installTraceArrows(
    api,
    ctx.ws,
    arrows,
    highlights,
    `vn-trace-d-${Date.now().toString(36)}`
  );
  const note =
    offSheet > 0 ? ` (${offSheet} ô phụ thuộc ở trang tính khác không được vẽ.)` : "";
  return {
    disposables,
    message: `Đã dò ${cells.length} ô phụ thuộc${note}`,
  };
}

/* --------------------- Function catalog & arguments ----------------------- */

export interface ParamInfo {
  readonly name: string;
  readonly detail: string;
  readonly require: boolean;
  readonly repeat: boolean;
}

export interface FunctionSpec {
  readonly name: string;
  readonly category: string;
  readonly syntax: string;
  readonly abstract: string;
  readonly description: string;
  readonly params: readonly ParamInfo[];
}

export interface FunctionCallSpan {
  readonly name: string;
  readonly start: number;
  readonly end: number;
  readonly args: readonly string[];
}

function skipLiteral(text: string, i: number): number {
  const open = text[i];
  if (open === '"' || open === "'") {
    for (let j = i + 1; j < text.length; j++) {
      if (text[j] !== open) continue;
      if (text[j + 1] === open) {
        j++;
        continue;
      }
      return j + 1;
    }
    return text.length;
  }
  if (open === "{") {
    const close = text.indexOf("}", i + 1);
    return close === -1 ? text.length : close + 1;
  }
  return i + 1;
}

export function splitTopLevelArgs(text: string): string[] {
  if (text.trim() === "") return [];
  const args: string[] = [];
  let depth = 0;
  let from = 0;
  let i = 0;
  while (i < text.length) {
    const ch = text[i]!;
    if (ch === '"' || ch === "'" || ch === "{") {
      i = skipLiteral(text, i);
      continue;
    }
    if (ch === "(") depth++;
    else if (ch === ")") depth--;
    else if (ch === "," && depth === 0) {
      args.push(text.slice(from, i).trim());
      from = i + 1;
    }
    i++;
  }
  args.push(text.slice(from).trim());
  return args;
}

const NAME_TAIL = /[A-Za-z0-9_.]/;

export function findFunctionCallAtCaret(formula: string, caret: number): FunctionCallSpan | null {
  const stack: { nameStart: number; open: number }[] = [];
  const calls: FunctionCallSpan[] = [];
  let i = 0;
  while (i < formula.length) {
    const ch = formula[i]!;
    if (ch === '"' || ch === "'" || ch === "{") {
      i = skipLiteral(formula, i);
      continue;
    }
    if (ch === "(") {
      let nameStart = i;
      while (nameStart > 0 && NAME_TAIL.test(formula[nameStart - 1]!)) nameStart--;
      if (nameStart < i && /[A-Za-z_]/.test(formula[nameStart]!)) {
        stack.push({ nameStart, open: i });
      } else {
        stack.push({ nameStart: -1, open: i });
      }
    } else if (ch === ")") {
      const frame = stack.pop();
      if (frame && frame.nameStart >= 0) {
        calls.push({
          name: formula.slice(frame.nameStart, frame.open).toUpperCase(),
          start: frame.nameStart,
          end: i + 1,
          args: splitTopLevelArgs(formula.slice(frame.open + 1, i)),
        });
      }
    }
    i++;
  }
  for (const frame of stack) {
    if (frame.nameStart >= 0) {
      calls.push({
        name: formula.slice(frame.nameStart, frame.open).toUpperCase(),
        start: frame.nameStart,
        end: formula.length,
        args: splitTopLevelArgs(formula.slice(frame.open + 1)),
      });
    }
  }
  const matching = calls.filter((c) => caret >= c.start && caret <= c.end);
  if (matching.length === 0) return null;
  matching.sort((a, b) => a.end - a.start - (b.end - b.start));
  return matching[0] ?? null;
}

export function parseSyntaxParams(syntax: string): ParamInfo[] {
  const open = syntax.indexOf("(");
  const close = syntax.lastIndexOf(")");
  if (open < 0 || close <= open) return [];
  const inner = syntax.slice(open + 1, close).trim();
  if (!inner) return [];
  const tokens = splitTopLevelArgs(inner);
  const hasEllipsis = tokens.some((tk) => tk === "…" || tk === "...");
  const params: ParamInfo[] = [];
  for (const raw of tokens) {
    if (raw === "…" || raw === "...") continue;
    const optional = raw.startsWith("[") && raw.endsWith("]");
    const name = optional ? raw.slice(1, -1).trim() : raw.trim();
    if (!name) continue;
    params.push({
      name,
      detail: "",
      require: !optional,
      repeat: false,
    });
  }
  if (hasEllipsis && params.length > 0) {
    const last = params[params.length - 1]!;
    params[params.length - 1] = { ...last, repeat: true };
  }
  return params;
}

const CATEGORY_BY_TYPE: Partial<Record<FunctionType, string>> = {
  [FunctionType.Financial]: "Tài chính",
  [FunctionType.Date]: "Ngày & Giờ",
  [FunctionType.Math]: "Toán học",
  [FunctionType.Statistical]: "Thống kê",
  [FunctionType.Lookup]: "Tra cứu",
  [FunctionType.Database]: "Cơ sở dữ liệu",
  [FunctionType.Text]: "Văn bản",
  [FunctionType.Logical]: "Logic",
  [FunctionType.Information]: "Thông tin",
  [FunctionType.Engineering]: "Kỹ thuật",
  [FunctionType.Cube]: "Khối dữ liệu",
  [FunctionType.Compatibility]: "Tương thích",
  [FunctionType.Web]: "Web",
  [FunctionType.Array]: "Mảng",
  [FunctionType.User]: "Khác",
};

const BUILTIN_FALLBACK_SPECS: readonly FunctionSpec[] = [
  { name: "SUM", category: "Toán học", syntax: "SUM(number1, [number2], …)", abstract: "Cộng tất cả các số trong vùng ô.", description: "Tính tổng giá trị số trong các ô hoặc vùng tham chiếu.", params: parseSyntaxParams("SUM(number1, [number2], …)") },
  { name: "AVERAGE", category: "Thống kê", syntax: "AVERAGE(number1, [number2], …)", abstract: "Tính giá trị trung bình cộng.", description: "Trả về trung bình cộng của các đối số dạng số.", params: parseSyntaxParams("AVERAGE(number1, [number2], …)") },
  { name: "COUNT", category: "Thống kê", syntax: "COUNT(value1, [value2], …)", abstract: "Đếm số ô chứa giá trị số.", description: "Đếm các ô có chứa số trong vùng tham chiếu.", params: parseSyntaxParams("COUNT(value1, [value2], …)") },
  { name: "COUNTIF", category: "Thống kê", syntax: "COUNTIF(range, criteria)", abstract: "Đếm số ô thỏa mãn điều kiện.", description: "Đếm số lượng ô trong vùng đáp ứng một tiêu chí cụ thể.", params: parseSyntaxParams("COUNTIF(range, criteria)") },
  { name: "SUMIF", category: "Toán học", syntax: "SUMIF(range, criteria, [sum_range])", abstract: "Cộng có điều kiện theo tiêu chí.", description: "Tính tổng các ô thỏa mãn điều kiện cho trước.", params: parseSyntaxParams("SUMIF(range, criteria, [sum_range])") },
  { name: "SUMIFS", category: "Toán học", syntax: "SUMIFS(sum_range, criteria_range1, criteria1, …)", abstract: "Cộng với nhiều điều kiện.", description: "Tính tổng các ô đáp ứng đồng thời nhiều tiêu chí.", params: parseSyntaxParams("SUMIFS(sum_range, criteria_range1, criteria1, …)") },
  { name: "IF", category: "Logic", syntax: "IF(logical_test, value_if_true, [value_if_false])", abstract: "Kiểm tra điều kiện đúng/sai.", description: "Trả về một giá trị nếu điều kiện đúng và giá trị khác nếu sai.", params: parseSyntaxParams("IF(logical_test, value_if_true, [value_if_false])") },
  { name: "IFERROR", category: "Logic", syntax: "IFERROR(value, value_if_error)", abstract: "Trả về giá trị thay thế khi lỗi.", description: "Bắt lỗi công thức và thay bằng giá trị thân thiện hơn.", params: parseSyntaxParams("IFERROR(value, value_if_error)") },
  { name: "VLOOKUP", category: "Tra cứu", syntax: "VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])", abstract: "Tra cứu theo cột đầu tiên của bảng.", description: "Tìm kiếm giá trị ở cột ngoài cùng bên trái và trả về dữ liệu ở cột chỉ định.", params: parseSyntaxParams("VLOOKUP(lookup_value, table_array, col_index_num, [range_lookup])") },
  { name: "XLOOKUP", category: "Tra cứu", syntax: "XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found])", abstract: "Tra cứu linh hoạt theo hàng hoặc cột.", description: "Tìm một mục trong mảng và trả về mục tương ứng từ mảng kết quả.", params: parseSyntaxParams("XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found])") },
  { name: "INDEX", category: "Tra cứu", syntax: "INDEX(array, row_num, [column_num])", abstract: "Trả về giá trị tại vị trí dòng/cột.", description: "Lấy phần tử ở giao điểm dòng và cột trong mảng hoặc vùng.", params: parseSyntaxParams("INDEX(array, row_num, [column_num])") },
  { name: "MATCH", category: "Tra cứu", syntax: "MATCH(lookup_value, lookup_array, [match_type])", abstract: "Tìm vị trí tương đối của phần tử.", description: "Trả về thứ tự vị trí của giá trị trong một vùng 1 chiều.", params: parseSyntaxParams("MATCH(lookup_value, lookup_array, [match_type])") },
  { name: "ROUND", category: "Toán học", syntax: "ROUND(number, num_digits)", abstract: "Làm tròn số đến số chữ số chỉ định.", description: "Làm tròn một số theo số chữ số thập phân mong muốn.", params: parseSyntaxParams("ROUND(number, num_digits)") },
  { name: "CONCAT", category: "Văn bản", syntax: "CONCAT(text1, [text2], …)", abstract: "Nối nhiều chuỗi văn bản.", description: "Kết hợp văn bản từ nhiều vùng hoặc chuỗi thành một chuỗi duy nhất.", params: parseSyntaxParams("CONCAT(text1, [text2], …)") },
  { name: "PMT", category: "Tài chính", syntax: "PMT(rate, nper, pv, [fv], [type])", abstract: "Tính khoản thanh toán định kỳ cho khoản vay.", description: "Tính số tiền phải trả mỗi kỳ dựa trên lãi suất cố định.", params: parseSyntaxParams("PMT(rate, nper, pv, [fv], [type])") },
];

function functionSyntax(info: Pick<IFunctionInfo, "functionName" | "functionParameter">): string {
  const parts = info.functionParameter.map((param) =>
    param.require ? param.name : `[${param.name}]`
  );
  if (info.functionParameter.some((param) => param.repeat)) parts.push("…");
  return `${info.functionName}(${parts.join(", ")})`;
}

export function readLiveFunctionCatalog(univer: Univer | null): FunctionSpec[] {
  const byName = new Map<string, FunctionSpec>();
  if (univer) {
    try {
      const descService = univer.__getInjector().get(IDescriptionService);
      const live = [...descService.getDescriptions().values()];
      for (const info of live) {
        const category = CATEGORY_BY_TYPE[info.functionType] ?? "Khác";
        const name = info.functionName.toUpperCase();
        byName.set(name, {
          name,
          category,
          syntax: functionSyntax({ ...info, functionName: name }),
          abstract: info.abstract || "",
          description: info.description || info.abstract || "",
          params: info.functionParameter.map((param) => ({
            name: param.name,
            detail: param.detail || "",
            require: param.require === 1,
            repeat: param.repeat === 1,
          })),
        });
      }
    } catch {
      // Fallback to built-in Vietnamese specs if description service is unavailable
    }
  }
  for (const spec of BUILTIN_FALLBACK_SPECS) {
    if (!byName.has(spec.name)) byName.set(spec.name, spec);
  }
  for (const cat of FUNCTION_CATEGORIES) {
    for (const fn of cat.functions) {
      if (!byName.has(fn)) {
        const syntax = `${fn}(value1, [value2], …)`;
        byName.set(fn, {
          name: fn,
          category: cat.label,
          syntax,
          abstract: `Hàm ${cat.label.toLowerCase()} chuẩn Excel.`,
          description: `Chèn hàm ${fn} vào ô đang chọn.`,
          params: parseSyntaxParams(syntax),
        });
      }
    }
  }
  return [...byName.values()].sort((a, b) => a.name.localeCompare(b.name));
}

/* ----------------------------- Defined Names ------------------------------ */

export interface DefinedNameRow {
  readonly name: string;
  readonly ref: string;
  readonly scopeSheetId: string | null;
  readonly scopeLabel: string;
}

export type DefinedNameAction =
  | { kind: "add"; name: string; ref: string; sheetId: string | null }
  | {
      kind: "update";
      originalName: string;
      scopeSheetId: string | null;
      name: string;
      ref: string;
    }
  | { kind: "remove"; name: string; scopeSheetId: string | null };

const VALID_DEFINED_NAME_RE = /^[A-Za-z_\u00C0-\u1EF9][A-Za-z0-9_.\u00C0-\u1EF9]*$/;

export function listDefinedNames(api: SheetsApi): DefinedNameRow[] {
  const ctx = getCtx(api);
  if (!ctx) return [];
  const sheetsById = new Map(ctx.wb.getSheets().map((s) => [s.getSheetId(), s.getSheetName()]));
  return ctx.wb.getDefinedNames().map((dn) => {
    const localId = dn.getLocalSheetId();
    const scopeSheetId = localId && localId !== "AllDefaultWorkbook" ? localId : null;
    return {
      name: dn.getName(),
      ref: dn.getFormulaOrRefString(),
      scopeSheetId,
      scopeLabel: scopeSheetId ? (sheetsById.get(scopeSheetId) ?? scopeSheetId) : "Sổ làm việc",
    };
  });
}

export function applyDefinedNameAction(api: SheetsApi, action: DefinedNameAction): string | null {
  const ctx = getCtx(api);
  if (!ctx) return "Sổ làm việc chưa sẵn sàng.";

  if (action.kind === "remove") {
    const target = ctx.wb.getDefinedNames().find((dn) => {
      const localId = dn.getLocalSheetId();
      const norm = localId && localId !== "AllDefaultWorkbook" ? localId : null;
      return dn.getName() === action.name && norm === action.scopeSheetId;
    });
    if (!target) return `Không tìm thấy tên "${action.name}".`;
    target.delete();
    return null;
  }

  const trimmedName = action.name.trim();
  const trimmedRef = action.ref.trim();
  if (!VALID_DEFINED_NAME_RE.test(trimmedName)) {
    return "Tên không hợp lệ (bắt đầu bằng chữ cái hoặc _, không có dấu cách).";
  }
  if (!trimmedRef) {
    return "Hãy nhập vùng tham chiếu (ví dụ: =Sheet1!$A$1:$B$10).";
  }
  const normalizedRef = trimmedRef.startsWith("=") ? trimmedRef : `=${trimmedRef}`;

  if (action.kind === "add") {
    const existing = listDefinedNames(api).find(
      (r) =>
        r.name.toLowerCase() === trimmedName.toLowerCase() && r.scopeSheetId === action.sheetId
    );
    if (existing) {
      return `Tên "${trimmedName}" đã tồn tại trong phạm vi này.`;
    }
    try {
      const builder = ctx.wb
        .newDefinedNameBuilder()
        .setName(trimmedName)
        .setRef(normalizedRef);
      if (action.sheetId) {
        const ws = ctx.wb.getSheets().find((s) => s.getSheetId() === action.sheetId);
        if (ws) builder.setScopeToWorksheet(ws);
      } else {
        builder.setScopeToWorkbook();
      }
      ctx.wb.insertDefinedNameBuilder(builder.build());
      return null;
    } catch (err) {
      return err instanceof Error ? err.message : "Không thể thêm tên đã xác định.";
    }
  }

  const target = ctx.wb.getDefinedNames().find((dn) => {
    const localId = dn.getLocalSheetId();
    const norm = localId && localId !== "AllDefaultWorkbook" ? localId : null;
    return dn.getName() === action.originalName && norm === action.scopeSheetId;
  });
  if (!target) return `Không tìm thấy tên "${action.originalName}".`;
  try {
    if (trimmedName !== action.originalName) target.setName(trimmedName);
    target.setRef(normalizedRef);
    return null;
  } catch (err) {
    return err instanceof Error ? err.message : "Không thể cập nhật tên đã xác định.";
  }
}

export function activeSelectionAbsoluteRef(api: SheetsApi): string {
  const ctx = getCtx(api);
  if (!ctx) return "";
  const range = ctx.wb.getActiveRange();
  if (!range) return "";
  const b = range.getRange();
  const sheetName = ctx.ws.getSheetName();
  const quoted = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheetName)
    ? sheetName
    : `'${sheetName.replaceAll("'", "''")}'`;
  const a = `$${columnLabel(b.startColumn)}$${b.startRow + 1}`;
  if (b.startRow === b.endRow && b.startColumn === b.endColumn) {
    return `=${quoted}!${a}`;
  }
  const c = `$${columnLabel(b.endColumn)}$${b.endRow + 1}`;
  return `=${quoted}!${a}:${c}`;
}
