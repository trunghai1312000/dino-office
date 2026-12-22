import type { Editor } from "@tiptap/core";
import type { Node as PMNode } from "@tiptap/pm/model";

/**
 * Word-compatible table formula evaluator (`=SUM(ABOVE) \# "0.00"`)
 * and table sorting engine for VN-Office DOCX.
 * 100% offline, pure TypeScript.
 */

export const FORMULA_FUNCTIONS = [
  "SUM",
  "AVERAGE",
  "COUNT",
  "MIN",
  "MAX",
  "PRODUCT",
  "ABS",
  "INT",
  "ROUND",
  "MOD",
  "SIGN",
  "IF",
  "AND",
  "OR",
  "NOT",
  "TRUE",
  "FALSE",
  "DEFINED",
] as const;

export const FORMULA_NUMBER_FORMATS = [
  "#,##0",
  "#,##0.00",
  "0",
  "0%",
  "0.00",
  "0.00%",
] as const;

const DIRECTIONS = ["ABOVE", "BELOW", "LEFT", "RIGHT"] as const;
type Direction = (typeof DIRECTIONS)[number];

export interface FormulaGrid {
  rows: number;
  cols: number;
  text(row: number, col: number): string | null;
}

export interface FormulaCell {
  row: number;
  col: number;
}

export interface TableSortOptions {
  colIndex: number;
  type: "text" | "number" | "date";
  direction: "asc" | "desc";
  hasHeaderRow: boolean;
}

export function isFormulaInstr(instr: string): boolean {
  return instr.trimStart().startsWith("=");
}

/** `=SUM(ABOVE) \# "0.00"` -> `{ expr, format }` */
export function parseFormulaInstr(
  instr: string
): { expr: string; format: string | null } | null {
  const text = instr.trim();
  if (!text.startsWith("=")) return null;
  const body = text.slice(1);
  const at = body.search(/\\#/);
  if (at < 0) return { expr: body.trim(), format: null };
  const picture = /^\\#\s*(?:"([^"]*)"|(\S+))\s*$/.exec(body.slice(at));
  if (!picture) return null;
  return {
    expr: body.slice(0, at).trim(),
    format: picture[1] ?? picture[2] ?? "",
  };
}

export function buildFormulaInstr(expr: string, format?: string | null): string {
  const body = expr.trim().replace(/^=?\s*/, "=");
  const fmt = format?.trim();
  return fmt ? `${body} \\# "${fmt}"` : body;
}

/** Extract the first numeric value in a cell (`$1,234.50` -> `1234.5`, `(12)` -> `-12`, `100.000₫` -> handles commas/dots). */
export function cellNumber(text: string): number | null {
  const cleaned = text.replace(/\u00a0/g, " ").trim();
  if (!cleaned) return null;
  const match =
    /(\()?\s*([-−]?)\s*[$€£¥₫]?\s*(\d[\d,]*(?:\.\d+)?|\.\d+)\s*[%₫$€£¥]?(\))?/.exec(
      cleaned
    );
  if (!match) return null;
  const value = Number(match[3].replace(/,/g, ""));
  if (!Number.isFinite(value)) return null;
  const isParenNeg = Boolean(match[1] && match[4]);
  const negative = match[2] !== "" || isParenNeg;
  return negative ? -value : value;
}

export function formatFormulaNumber(
  value: number,
  format: string | null | undefined
): string {
  if (!Number.isFinite(value)) return "#ERR";
  const fmt = format?.trim() || "";
  if (!fmt) {
    return Number.isInteger(value)
      ? value.toLocaleString("en-US")
      : value.toLocaleString("en-US", { maximumFractionDigits: 4 });
  }
  if (fmt === "0") return String(Math.round(value));
  if (fmt === "0.00") return value.toFixed(2);
  if (fmt === "#,##0") {
    return Math.round(value).toLocaleString("en-US");
  }
  if (fmt === "#,##0.00") {
    return value.toLocaleString("en-US", {
      minimumFractionDigits: 2,
      maximumFractionDigits: 2,
    });
  }
  if (fmt === "0%") return `${Math.round(value * 100)}%`;
  if (fmt === "0.00%") return `${(value * 100).toFixed(2)}%`;

  const decMatch = /\.([0]+)/.exec(fmt);
  const decimals = decMatch ? decMatch[1].length : 0;
  const useGrouping = fmt.includes(",");
  const suffixPct = fmt.includes("%");
  const scaled = suffixPct ? value * 100 : value;
  const formatted = scaled.toLocaleString("en-US", {
    useGrouping,
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  });
  return suffixPct ? `${formatted}%` : formatted;
}

type Token =
  | { kind: "num"; value: number }
  | { kind: "name"; value: string }
  | { kind: "op"; value: string };

function tokenize(expr: string): Token[] | null {
  const tokens: Token[] = [];
  const pattern =
    /\s*(?:(\d+(?:\.\d+)?|\.\d+)|([\p{L}_][\p{L}\p{N}_]*)|(<>|<=|>=|[-+*/^(),;:=<>]))/uy;
  let at = 0;
  while (at < expr.length) {
    if (/^\s*$/.test(expr.slice(at))) break;
    pattern.lastIndex = at;
    const match = pattern.exec(expr);
    if (!match) return null;
    if (match[1] !== undefined)
      tokens.push({ kind: "num", value: Number(match[1]) });
    else if (match[2] !== undefined)
      tokens.push({ kind: "name", value: match[2].toUpperCase() });
    else tokens.push({ kind: "op", value: match[3] });
    at = pattern.lastIndex;
  }
  return tokens;
}

const CELL_REF = /^([A-Z]{1,2})(\d+)$/;
const COLUMN_REF = /^[A-Z]{1,2}$/;

function columnIndex(letters: string): number {
  let col = 0;
  for (const letter of letters) {
    col = col * 26 + (letter.charCodeAt(0) - 64);
  }
  return col - 1;
}

function cellRef(name: string): FormulaCell | null {
  const match = CELL_REF.exec(name);
  if (!match) return null;
  const row = Number(match[2]);
  return row >= 1 ? { row: row - 1, col: columnIndex(match[1]) } : null;
}

function directionValues(
  grid: FormulaGrid,
  self: FormulaCell,
  direction: Direction
): number[] {
  const step: [number, number] =
    direction === "ABOVE"
      ? [-1, 0]
      : direction === "BELOW"
        ? [1, 0]
        : direction === "LEFT"
          ? [0, -1]
          : [0, 1];
  const values: number[] = [];
  let row = self.row + step[0];
  let col = self.col + step[1];
  while (row >= 0 && row < grid.rows && col >= 0 && col < grid.cols) {
    const text = grid.text(row, col);
    if (text !== null) {
      if (text.trim() === "") break;
      const value = cellNumber(text);
      if (value !== null) values.push(value);
    }
    row += step[0];
    col += step[1];
  }
  return values;
}

const COMPARISONS: Record<string, (a: number, b: number) => boolean> = {
  "=": (a, b) => a === b,
  "<>": (a, b) => a !== b,
  "<": (a, b) => a < b,
  "<=": (a, b) => a <= b,
  ">": (a, b) => a > b,
  ">=": (a, b) => a >= b,
};

function evaluateTokens(
  tokens: Token[],
  grid: FormulaGrid,
  self: FormulaCell
): number {
  let at = 0;
  const peek = () => tokens[at];
  const isOp = (v: string) => peek()?.kind === "op" && peek()?.value === v;
  const expect = (v: string) => {
    if (!isOp(v)) throw new Error(`Thiếu ký tự "${v}"`);
    at++;
  };
  const endsArg = (t: Token | undefined) =>
    !t || (t.kind === "op" && /^[,;)]$/.test(t.value));

  const readBlock = (
    top: number,
    left: number,
    bottom: number,
    right: number
  ): number[] => {
    if (top < 0 || left < 0 || bottom >= grid.rows || right >= grid.cols) {
      throw new Error("Tham chiếu ô nằm ngoài phạm vi bảng");
    }
    const vals: number[] = [];
    for (let r = top; r <= bottom; r++) {
      for (let c = left; c <= right; c++) {
        if (r === self.row && c === self.col) continue;
        const txt = grid.text(r, c);
        const num = txt === null ? null : cellNumber(txt);
        if (num !== null) vals.push(num);
      }
    }
    return vals;
  };

  const tryReference = (): number[] | null => {
    const first = tokens[at];
    const colon = tokens[at + 1];
    const last = tokens[at + 2];
    const ranged = colon?.kind === "op" && colon.value === ":";

    if (first?.kind === "num" && ranged && last?.kind === "num") {
      at += 3;
      const [top, bottom] = [first.value, last.value].sort((a, b) => a - b);
      return readBlock(top - 1, 0, bottom - 1, grid.cols - 1);
    }
    if (first?.kind !== "name") return null;

    if (ranged && last?.kind === "name") {
      if (COLUMN_REF.test(first.value) && COLUMN_REF.test(last.value)) {
        at += 3;
        const [left, right] = [
          columnIndex(first.value),
          columnIndex(last.value),
        ].sort((a, b) => a - b);
        return readBlock(0, left, grid.rows - 1, right);
      }
      const a = cellRef(first.value);
      const b = cellRef(last.value);
      if (!a || !b) return null;
      at += 3;
      return readBlock(
        Math.min(a.row, b.row),
        Math.min(a.col, b.col),
        Math.max(a.row, b.row),
        Math.max(a.col, b.col)
      );
    }

    const ref = cellRef(first.value);
    if (!ref || !endsArg(colon)) return null;
    at++;
    return readBlock(ref.row, ref.col, ref.row, ref.col);
  };

  const parseArgList = (fnName: string): number[] => {
    const values: number[] = [];
    if (isOp(")")) return values;
    while (true) {
      const tok = peek();
      if (
        tok?.kind === "name" &&
        (DIRECTIONS as readonly string[]).includes(tok.value) &&
        endsArg(tokens[at + 1])
      ) {
        at++;
        values.push(...directionValues(grid, self, tok.value as Direction));
      } else {
        const refVals = tryReference();
        if (refVals !== null) {
          values.push(...refVals);
        } else if (fnName === "DEFINED") {
          throw new Error("Tham số DEFINED không hợp lệ");
        } else {
          values.push(parseComparison());
        }
      }
      if (isOp(",") || isOp(";")) {
        at++;
        continue;
      }
      break;
    }
    return values;
  };

  const callFunction = (name: string): number => {
    if (name === "TRUE") return 1;
    if (name === "FALSE") return 0;
    if (!isOp("(")) throw new Error(`Hàm "${name}" cần dấu ngoặc "("`);
    at++;

    if (name === "DEFINED") {
      const tok = peek();
      let ok = false;
      if (tok?.kind === "name") {
        const ref = cellRef(tok.value);
        if (ref && ref.row < grid.rows && ref.col < grid.cols) ok = true;
        at++;
      } else {
        try {
          parseComparison();
          ok = true;
        } catch {
          ok = false;
        }
      }
      expect(")");
      return ok ? 1 : 0;
    }

    if (name === "IF") {
      const cond = parseComparison();
      if (!(isOp(",") || isOp(";"))) throw new Error("Hàm IF cần 3 tham số");
      at++;
      const trueVal = parseComparison();
      let falseVal = 0;
      if (isOp(",") || isOp(";")) {
        at++;
        falseVal = parseComparison();
      }
      expect(")");
      return cond !== 0 ? trueVal : falseVal;
    }

    const args = parseArgList(name);
    expect(")");
    const finite = args.filter((v) => !Number.isNaN(v));

    switch (name) {
      case "SUM":
        return finite.reduce((s, v) => s + v, 0);
      case "AVERAGE":
        return finite.length
          ? finite.reduce((s, v) => s + v, 0) / finite.length
          : 0;
      case "COUNT":
        return finite.length;
      case "MIN":
        return finite.length ? Math.min(...finite) : 0;
      case "MAX":
        return finite.length ? Math.max(...finite) : 0;
      case "PRODUCT":
        return finite.reduce((p, v) => p * v, 1);
      case "ABS":
        return Math.abs(args[0] ?? 0);
      case "INT":
        return Math.floor(args[0] ?? 0);
      case "ROUND": {
        const n = args[0] ?? 0;
        const d = Math.trunc(args[1] ?? 0);
        const factor = 10 ** d;
        return Math.round(n * factor) / factor;
      }
      case "MOD": {
        const a = args[0] ?? 0;
        const b = args[1] ?? 0;
        return b === 0 ? NaN : a - b * Math.floor(a / b);
      }
      case "SIGN": {
        const v = args[0] ?? 0;
        return v > 0 ? 1 : v < 0 ? -1 : 0;
      }
      case "AND":
        return finite.every((v) => v !== 0) ? 1 : 0;
      case "OR":
        return finite.some((v) => v !== 0) ? 1 : 0;
      case "NOT":
        return (args[0] ?? 0) === 0 ? 1 : 0;
      default:
        throw new Error(`Hàm "${name}" chưa được hỗ trợ`);
    }
  };

  const parsePrimary = (): number => {
    const tok = peek();
    if (!tok) throw new Error("Biểu thức chưa hoàn chỉnh");
    if (tok.kind === "num") {
      at++;
      return tok.value;
    }
    if (isOp("(")) {
      at++;
      const v = parseComparison();
      expect(")");
      return v;
    }
    if (tok.kind === "name") {
      const ref = cellRef(tok.value);
      if (ref && !isOp("(")) {
        // Standalone cell reference in expression like `=A1+B1`
        at++;
        if (ref.row >= grid.rows || ref.col >= grid.cols) {
          throw new Error(`Ô ${tok.value} nằm ngoài bảng`);
        }
        const txt = grid.text(ref.row, ref.col);
        return txt === null ? 0 : cellNumber(txt) ?? 0;
      }
      at++;
      return callFunction(tok.value);
    }
    throw new Error(`Ký tự không hợp lệ: "${tok.value}"`);
  };

  const parseUnary = (): number => {
    if (isOp("-")) {
      at++;
      return -parseUnary();
    }
    if (isOp("+")) {
      at++;
      return parseUnary();
    }
    return parsePrimary();
  };

  const parsePower = (): number => {
    const base = parseUnary();
    if (isOp("^")) {
      at++;
      return base ** parseUnary();
    }
    return base;
  };

  const parseMulDiv = (): number => {
    let left = parsePower();
    while (isOp("*") || isOp("/")) {
      const op = tokens[at++].value;
      const right = parsePower();
      left = op === "*" ? left * right : right === 0 ? NaN : left / right;
    }
    return left;
  };

  const parseAddSub = (): number => {
    let left = parseMulDiv();
    while (isOp("+") || isOp("-")) {
      const op = tokens[at++].value;
      const right = parseMulDiv();
      left = op === "+" ? left + right : left - right;
    }
    return left;
  };

  const parseComparison = (): number => {
    let left = parseAddSub();
    while (peek()?.kind === "op" && Object.hasOwn(COMPARISONS, peek()!.value)) {
      const op = tokens[at++].value;
      const right = parseAddSub();
      left = COMPARISONS[op](left, right) ? 1 : 0;
    }
    return left;
  };

  const result = parseComparison();
  if (at < tokens.length) {
    throw new Error(`Ký tự dư trong công thức: "${tokens[at].value}"`);
  }
  return result;
}

export function evaluateTableFormula(
  instr: string,
  grid: FormulaGrid,
  self: FormulaCell
): { value: number; formatted: string } | { error: string } {
  const parsed = parseFormulaInstr(instr);
  if (!parsed) {
    return { error: "Công thức phải bắt đầu bằng dấu '=' (ví dụ: =SUM(ABOVE))" };
  }
  const tokens = tokenize(parsed.expr);
  if (!tokens || tokens.length === 0) {
    return { error: "Biểu thức rỗng hoặc chứa ký tự không hợp lệ" };
  }
  try {
    const value = evaluateTokens(tokens, grid, self);
    if (Number.isNaN(value) || !Number.isFinite(value)) {
      return { error: "Lỗi tính toán (ví dụ: chia cho 0)" };
    }
    return { value, formatted: formatFormulaNumber(value, parsed.format) };
  } catch (err) {
    return { error: err instanceof Error ? err.message : "Công thức không hợp lệ" };
  }
}

export function suggestDefaultFormula(
  grid: FormulaGrid,
  self: FormulaCell
): string {
  const above = directionValues(grid, self, "ABOVE");
  if (above.length > 0) return "=SUM(ABOVE)";
  const left = directionValues(grid, self, "LEFT");
  if (left.length > 0) return "=SUM(LEFT)";
  return "=SUM(ABOVE)";
}

function findEnclosingTable(
  editor: Editor
): { tableNode: PMNode; tablePos: number; rowIndex: number; colIndex: number } | null {
  const { $from } = editor.state.selection;
  for (let d = $from.depth; d > 0; d--) {
    const node = $from.node(d);
    if (node.type.name === "table") {
      const tablePos = $from.before(d);
      const rowIndex = $from.depth > d ? $from.index(d) : 0;
      const colIndex = $from.depth > d + 1 ? $from.index(d + 1) : 0;
      return { tableNode: node, tablePos, rowIndex, colIndex };
    }
  }
  return null;
}

export function extractActiveTableGrid(editor: Editor): {
  grid: FormulaGrid;
  self: FormulaCell;
  headers: string[];
  colCount: number;
  rowCount: number;
} | null {
  const found = findEnclosingTable(editor);
  if (!found) return null;
  const { tableNode, rowIndex, colIndex } = found;

  const matrix: Array<Array<string | null>> = [];
  let maxCols = 0;

  tableNode.forEach((rowNode) => {
    const rowArr: Array<string | null> = [];
    let c = 0;
    rowNode.forEach((cellNode) => {
      const colspan = Math.max(1, Number(cellNode.attrs.colspan) || 1);
      const text = cellNode.textContent;
      rowArr[c] = text;
      for (let k = 1; k < colspan; k++) rowArr[c + k] = null;
      c += colspan;
    });
    if (c > maxCols) maxCols = c;
    matrix.push(rowArr);
  });

  const rows = matrix.length;
  const cols = maxCols;
  const grid: FormulaGrid = {
    rows,
    cols,
    text: (r, c) => matrix[r]?.[c] ?? null,
  };

  // Map colIndex in current row accounting for colspan
  let realCol = 0;
  const curRow = tableNode.child(Math.min(rowIndex, Math.max(0, rows - 1)));
  curRow.forEach((cellNode, _offset, idx) => {
    if (idx < colIndex) {
      realCol += Math.max(1, Number(cellNode.attrs.colspan) || 1);
    }
  });

  const headers: string[] = [];
  for (let c = 0; c < cols; c++) {
    const letter = String.fromCharCode(65 + (c % 26));
    const h = (matrix[0]?.[c] ?? "").trim();
    headers.push(h ? `Cột ${letter}: ${h.slice(0, 28)}` : `Cột ${letter}`);
  }

  return {
    grid,
    self: { row: rowIndex, col: realCol },
    headers,
    colCount: cols,
    rowCount: rows,
  };
}

// ---- Table Sort Engine ----

function parseFlexibleDate(raw: string): number | null {
  const s = raw.trim();
  if (!s) return null;
  const dmy = /^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$/.exec(s);
  if (dmy) {
    const day = Number(dmy[1]);
    const month = Number(dmy[2]) - 1;
    let year = Number(dmy[3]);
    if (year < 100) year += year >= 70 ? 1900 : 2000;
    const dt = new Date(year, month, day);
    if (!Number.isNaN(dt.getTime())) return dt.getTime();
  }
  const ymd = /^(\d{4})[/-](\d{1,2})[/-](\d{1,2})$/.exec(s);
  if (ymd) {
    const dt = new Date(Number(ymd[1]), Number(ymd[2]) - 1, Number(ymd[3]));
    if (!Number.isNaN(dt.getTime())) return dt.getTime();
  }
  const ts = Date.parse(s);
  return Number.isNaN(ts) ? null : ts;
}

export function compareTableCellValues(
  a: string,
  b: string,
  type: "text" | "number" | "date"
): number {
  if (type === "number") {
    const na = cellNumber(a);
    const nb = cellNumber(b);
    if (na === null && nb === null) return 0;
    if (na === null) return 1;
    if (nb === null) return -1;
    return na - nb;
  }
  if (type === "date") {
    const da = parseFlexibleDate(a);
    const db = parseFlexibleDate(b);
    if (da === null && db === null) return 0;
    if (da === null) return 1;
    if (db === null) return -1;
    return da - db;
  }
  return a.trim().localeCompare(b.trim(), "vi", {
    numeric: true,
    sensitivity: "base",
  });
}

function getRowCellTextAtCol(rowNode: PMNode, targetCol: number): string {
  let c = 0;
  let found = "";
  rowNode.forEach((cellNode) => {
    const span = Math.max(1, Number(cellNode.attrs.colspan) || 1);
    if (targetCol >= c && targetCol < c + span) {
      found = cellNode.textContent;
    }
    c += span;
  });
  return found;
}

export function sortActiveEditorTable(
  editor: Editor,
  options: TableSortOptions
): { sortedRows: number } | { error: string } {
  const found = findEnclosingTable(editor);
  if (!found) return { error: "Vui lòng đặt con trỏ bên trong một bảng." };

  const { tableNode, tablePos } = found;
  const allRows: PMNode[] = [];
  tableNode.forEach((row) => allRows.push(row));

  const headerRows: PMNode[] = [];
  const bodyRows: PMNode[] = [];

  allRows.forEach((row, idx) => {
    let hasHeaderCell = false;
    row.forEach((cell) => {
      if (cell.type.name === "tableHeader") hasHeaderCell = true;
    });
    if ((options.hasHeaderRow && idx === 0) || hasHeaderCell) {
      headerRows.push(row);
    } else {
      bodyRows.push(row);
    }
  });

  if (bodyRows.length < 2) {
    return { error: "Bảng cần ít nhất 2 hàng dữ liệu để sắp xếp." };
  }

  // Guard against vertical merges in body rows
  for (const row of bodyRows) {
    let hasRowspan = false;
    row.forEach((cell) => {
      if (Number(cell.attrs.rowspan) > 1) hasRowspan = true;
    });
    if (hasRowspan) {
      return {
        error: "Không hỗ trợ sắp xếp bảng có ô gộp theo chiều dọc (rowspan).",
      };
    }
  }

  const dir = options.direction === "desc" ? -1 : 1;
  const sortedBody = [...bodyRows].sort((ra, rb) => {
    const va = getRowCellTextAtCol(ra, options.colIndex);
    const vb = getRowCellTextAtCol(rb, options.colIndex);
    return compareTableCellValues(va, vb, options.type) * dir;
  });

  const newTable = tableNode.type.create(tableNode.attrs, [
    ...headerRows,
    ...sortedBody,
  ]);
  const tr = editor.state.tr.replaceWith(
    tablePos,
    tablePos + tableNode.nodeSize,
    newTable
  );
  editor.view.dispatch(tr);
  return { sortedRows: sortedBody.length };
}
