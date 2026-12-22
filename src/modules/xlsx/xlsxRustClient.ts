import {
  BooleanNumber,
  BorderStyleTypes,
  CellValueType,
  HorizontalAlign,
  LocaleType,
  VerticalAlign,
  WrapStrategy,
  type IBorderData,
  type IBorderStyleData,
  type ICellData,
  type IColumnData,
  type IObjectMatrixPrimitiveType,
  type IRange,
  type IRowData,
  type IStyleData,
  type IWorkbookData,
  type IWorksheetData,
} from "@univerjs/core";
import { xlsxEngineCall } from "@/services/tauriBridge";

export interface RustBorderEdge {
  style: string;
  color?: string | null;
}

export interface RustCellStyle {
  fontFamily?: string | null;
  fontSize?: number | null;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  underlineStyle?: string | null;
  strikethrough?: boolean;
  vertAlign?: string | null;
  wrapText?: boolean;
  shrinkToFit?: boolean;
  fontColor?: string | null;
  fillColor?: string | null;
  horizontalAlignment?: string | null;
  verticalAlignment?: string | null;
  indent?: number | null;
  textRotation?: number | null;
  numberFormat?: string | null;
  borderTop?: RustBorderEdge | null;
  borderBottom?: RustBorderEdge | null;
  borderLeft?: RustBorderEdge | null;
  borderRight?: RustBorderEdge | null;
  borderDiagonal?: RustBorderEdge | null;
}

export interface RustColumnWidth {
  startColumn: number;
  endColumn: number;
  width?: number | null;
  hidden?: boolean;
}

export interface RustFreezePane {
  frozenColumns: number;
  frozenRows: number;
}

export interface RustSheetMetadata {
  id: string;
  name: string;
  rowCount: number;
  columnCount: number;
  columnWidths?: RustColumnWidth[];
  defaultRowHeight?: number | null;
  defaultColumnWidth?: number | null;
  freeze?: RustFreezePane | null;
  hidden?: boolean;
  tabColor?: string | null;
  showGridLines?: boolean;
  rightToLeft?: boolean;
  zoomScale?: number | null;
}

export interface RustWorkbookMetadata {
  sessionId: string;
  name: string;
  activeTab?: number;
  sheets: RustSheetMetadata[];
  styles?: RustCellStyle[];
}

export interface RustCellRecord {
  row: number;
  column: number;
  value?: string | number | boolean | null;
  formula?: string | null;
  styleIndex?: number | null;
}

export interface RustRowProperty {
  row: number;
  height?: number | null;
  customHeight?: boolean;
  hidden?: boolean;
}

export interface RustMergedRange {
  startRow: number;
  startColumn: number;
  endRow: number;
  endColumn: number;
}

export interface RustRangeResult {
  cells: RustCellRecord[];
  rows?: RustRowProperty[];
  merges?: RustMergedRange[];
}

const MAX_READ_ROWS = 2000;
const MAX_READ_COLS = 100;
const TARGET_CHUNK_CELLS = 40000;

export function mapBorderStyle(style: string): BorderStyleTypes {
  switch (style) {
    case "hair":
      return BorderStyleTypes.HAIR;
    case "dotted":
      return BorderStyleTypes.DOTTED;
    case "dashed":
      return BorderStyleTypes.DASHED;
    case "dashDot":
      return BorderStyleTypes.DASH_DOT;
    case "dashDotDot":
      return BorderStyleTypes.DASH_DOT_DOT;
    case "double":
      return BorderStyleTypes.DOUBLE;
    case "medium":
      return BorderStyleTypes.MEDIUM;
    case "mediumDashed":
      return BorderStyleTypes.MEDIUM_DASHED;
    case "mediumDashDot":
      return BorderStyleTypes.MEDIUM_DASH_DOT;
    case "mediumDashDotDot":
      return BorderStyleTypes.MEDIUM_DASH_DOT_DOT;
    case "slantDashDot":
      return BorderStyleTypes.SLANT_DASH_DOT;
    case "thick":
      return BorderStyleTypes.THICK;
    case "none":
      return BorderStyleTypes.NONE;
    default:
      return BorderStyleTypes.THIN;
  }
}

function toUniverBorder(edge?: RustBorderEdge | null): IBorderStyleData | undefined {
  if (!edge || !edge.style || edge.style === "none") return undefined;
  return {
    s: mapBorderStyle(edge.style),
    cl: { rgb: edge.color || "#000000" },
  };
}

function mapHorizontalAlign(value?: string | null): HorizontalAlign | undefined {
  switch (value) {
    case "left":
      return HorizontalAlign.LEFT;
    case "center":
    case "centerContinuous":
      return HorizontalAlign.CENTER;
    case "right":
      return HorizontalAlign.RIGHT;
    case "justify":
      return HorizontalAlign.JUSTIFIED;
    case "distributed":
      return HorizontalAlign.DISTRIBUTED;
    default:
      return undefined;
  }
}

function mapVerticalAlign(value?: string | null): VerticalAlign | undefined {
  switch (value) {
    case "top":
      return VerticalAlign.TOP;
    case "center":
    case "justify":
    case "distributed":
      return VerticalAlign.MIDDLE;
    case "bottom":
      return VerticalAlign.BOTTOM;
    default:
      return undefined;
  }
}

function convertRustStyle(style: RustCellStyle): IStyleData {
  const out: IStyleData = {};

  if (style.fontFamily) out.ff = style.fontFamily;
  if (typeof style.fontSize === "number" && style.fontSize > 0) {
    out.fs = style.fontSize;
  }
  if (style.bold) out.bl = BooleanNumber.TRUE;
  if (style.italic) out.it = BooleanNumber.TRUE;
  if (style.underline) out.ul = { s: BooleanNumber.TRUE };
  if (style.strikethrough) out.st = { s: BooleanNumber.TRUE };
  if (style.fontColor) out.cl = { rgb: style.fontColor };
  if (style.fillColor) out.bg = { rgb: style.fillColor };

  const ht = mapHorizontalAlign(style.horizontalAlignment);
  if (ht !== undefined) out.ht = ht;

  const vt = mapVerticalAlign(style.verticalAlignment);
  if (vt !== undefined) out.vt = vt;

  if (style.wrapText) {
    out.tb = WrapStrategy.WRAP;
  }

  if (style.numberFormat && style.numberFormat !== "General") {
    out.n = { pattern: style.numberFormat };
  }

  if (typeof style.textRotation === "number" && style.textRotation > 0) {
    if (style.textRotation === 255) {
      out.tr = { a: 0, v: BooleanNumber.TRUE };
    } else if (style.textRotation <= 90) {
      out.tr = { a: style.textRotation, v: BooleanNumber.FALSE };
    } else if (style.textRotation <= 180) {
      out.tr = { a: -(style.textRotation - 90), v: BooleanNumber.FALSE };
    }
  }

  const bd: IBorderData = {};
  const t = toUniverBorder(style.borderTop);
  const b = toUniverBorder(style.borderBottom);
  const l = toUniverBorder(style.borderLeft);
  const r = toUniverBorder(style.borderRight);
  if (t) bd.t = t;
  if (b) bd.b = b;
  if (l) bd.l = l;
  if (r) bd.r = r;
  if (Object.keys(bd).length > 0) out.bd = bd;

  return out;
}

function inferCellType(val: string | number | boolean): CellValueType {
  if (typeof val === "number") return CellValueType.NUMBER;
  if (typeof val === "boolean") return CellValueType.BOOLEAN;
  return CellValueType.STRING;
}

/**
 * Pure converter from GenOffice Rust `xlsx-engine` metadata + range results
 * into Univer `IWorkbookData`, preserving styles, borders, column widths,
 * row heights, merged cells, frozen panes, and formulas.
 */
export function rustWorkbookToUniverData(
  meta: RustWorkbookMetadata,
  rangesBySheetId: Record<string, RustRangeResult>,
  workbookId?: string
): Partial<IWorkbookData> {
  const styles: Record<string, IStyleData> = {};
  (meta.styles ?? []).forEach((st, idx) => {
    styles[`s${idx}`] = convertRustStyle(st);
  });

  const sheets: Record<string, Partial<IWorksheetData>> = {};
  const sheetOrder: string[] = [];

  for (let i = 0; i < meta.sheets.length; i++) {
    const sm = meta.sheets[i];
    const sheetId = sm.id || `sheet-${i + 1}`;
    sheetOrder.push(sheetId);

    const rangeResult = rangesBySheetId[sm.id] ?? { cells: [] };
    const cellData: IObjectMatrixPrimitiveType<ICellData> = {};

    let maxRowUsed = sm.rowCount ?? 0;
    let maxColUsed = sm.columnCount ?? 0;

    for (const rec of rangeResult.cells ?? []) {
      const hasFormula = typeof rec.formula === "string" && rec.formula.length > 0;
      const hasValue = rec.value !== null && rec.value !== undefined;
      const styleId =
        typeof rec.styleIndex === "number" && styles[`s${rec.styleIndex}`]
          ? `s${rec.styleIndex}`
          : undefined;

      if (!hasFormula && !hasValue && !styleId) continue;

      const cell: ICellData = {};
      if (hasFormula) {
        cell.f = rec.formula!.startsWith("=") ? rec.formula! : `=${rec.formula!}`;
      }
      if (hasValue) {
        cell.v = rec.value!;
        cell.t = inferCellType(rec.value!);
      }
      if (styleId) {
        cell.s = styleId;
      }

      if (!cellData[rec.row]) {
        cellData[rec.row] = {};
      }
      cellData[rec.row][rec.column] = cell;

      if (rec.row + 1 > maxRowUsed) maxRowUsed = rec.row + 1;
      if (rec.column + 1 > maxColUsed) maxColUsed = rec.column + 1;
    }

    const columnData: Record<number, Partial<IColumnData>> = {};
    for (const cw of sm.columnWidths ?? []) {
      const colEntry: Partial<IColumnData> = {};
      if (typeof cw.width === "number" && cw.width > 0) {
        colEntry.w = Math.round(cw.width * 7 + 5);
      }
      if (cw.hidden) {
        colEntry.hd = BooleanNumber.TRUE;
      }
      if (colEntry.w !== undefined || colEntry.hd !== undefined) {
        const end = Math.min(cw.endColumn, cw.startColumn + 500);
        for (let c = cw.startColumn; c <= end; c++) {
          columnData[c] = { ...colEntry };
        }
      }
    }

    const rowData: Record<number, Partial<IRowData>> = {};
    for (const rp of rangeResult.rows ?? []) {
      const rowEntry: Partial<IRowData> = {};
      if (typeof rp.height === "number" && rp.height > 0) {
        rowEntry.h = Math.round((rp.height * 96) / 72);
        rowEntry.ah = rowEntry.h;
      }
      if (rp.hidden) {
        rowEntry.hd = BooleanNumber.TRUE;
      }
      if (rowEntry.h !== undefined || rowEntry.hd !== undefined) {
        rowData[rp.row] = rowEntry;
      }
    }

    const mergeData: IRange[] = (rangeResult.merges ?? []).map((m) => ({
      startRow: m.startRow,
      startColumn: m.startColumn,
      endRow: m.endRow,
      endColumn: m.endColumn,
    }));

    const frozenRows = sm.freeze?.frozenRows ?? 0;
    const frozenCols = sm.freeze?.frozenColumns ?? 0;

    const worksheet: Partial<IWorksheetData> = {
      id: sheetId,
      name: sm.name || `Sheet${i + 1}`,
      tabColor: sm.tabColor || "",
      hidden: sm.hidden ? BooleanNumber.TRUE : BooleanNumber.FALSE,
      rowCount: Math.max(100, maxRowUsed + 50),
      columnCount: Math.max(26, maxColUsed + 10),
      defaultRowHeight:
        typeof sm.defaultRowHeight === "number" && sm.defaultRowHeight > 0
          ? Math.round((sm.defaultRowHeight * 96) / 72)
          : 24,
      defaultColumnWidth:
        typeof sm.defaultColumnWidth === "number" && sm.defaultColumnWidth > 0
          ? Math.round(sm.defaultColumnWidth * 7 + 5)
          : 88,
      showGridlines:
        sm.showGridLines === false ? BooleanNumber.FALSE : BooleanNumber.TRUE,
      freeze: {
        startRow: frozenRows,
        startColumn: frozenCols,
        ySplit: frozenRows,
        xSplit: frozenCols,
      },
      zoomRatio:
        typeof sm.zoomScale === "number" && sm.zoomScale >= 10 && sm.zoomScale <= 400
          ? sm.zoomScale / 100
          : 1,
      cellData,
      columnData,
      rowData,
      mergeData,
    };

    sheets[sheetId] = worksheet;
  }

  return {
    id: workbookId || meta.sessionId || `wb-${Date.now()}`,
    name: meta.name || "Bảng tính",
    appVersion: "0.25.1",
    locale: LocaleType.VI_VN,
    styles,
    sheetOrder,
    sheets,
  };
}

/**
 * Opens `.xlsx`, `.xls`, or `.ods` via GenOffice's embedded Rust `xlsx-engine`
 * (calamine + ironcalc) over Tauri IPC and converts it directly into Univer
 * `IWorkbookData`. Returns null when unavailable (e.g., browser preview or error)
 * so the caller can fall back to SheetJS.
 */
export async function importWorkbookWithRustEngineToUniver(
  filePath: string,
  workbookId?: string
): Promise<Partial<IWorkbookData> | null> {
  const openResp = await xlsxEngineCall({
    version: 1,
    requestId: `open-${Date.now()}`,
    command: "open",
    path: filePath,
    progressive: false,
    locale: "vi",
  });

  if (!openResp || !openResp.ok || !openResp.result) return null;
  const meta = openResp.result as unknown as RustWorkbookMetadata;
  if (!meta.sessionId || !Array.isArray(meta.sheets) || meta.sheets.length === 0) {
    if (meta.sessionId) {
      void xlsxEngineCall({
        version: 1,
        requestId: `close-${Date.now()}`,
        command: "close",
        sessionId: meta.sessionId,
      });
    }
    return null;
  }

  try {
    const rangesBySheetId: Record<string, RustRangeResult> = {};

    for (let i = 0; i < meta.sheets.length; i++) {
      const sm = meta.sheets[i];
      const maxRow = Math.min(sm.rowCount ?? 0, MAX_READ_ROWS);
      const maxCol = Math.min(sm.columnCount ?? 0, MAX_READ_COLS);

      if (maxRow <= 0 || maxCol <= 0) {
        rangesBySheetId[sm.id] = { cells: [], rows: [], merges: [] };
        continue;
      }

      const chunkRows = Math.max(1, Math.floor(TARGET_CHUNK_CELLS / maxCol));
      const allCells: RustCellRecord[] = [];
      const rowMap = new Map<number, RustRowProperty>();
      let merges: RustMergedRange[] = [];

      for (let startRow = 0; startRow < maxRow; startRow += chunkRows) {
        const endRow = Math.min(maxRow - 1, startRow + chunkRows - 1);
        const rangeResp = await xlsxEngineCall({
          version: 1,
          requestId: `range-${i}-${startRow}-${Date.now()}`,
          command: "read_range",
          sessionId: meta.sessionId,
          sheetId: sm.id,
          range: {
            startRow,
            endRow,
            startColumn: 0,
            endColumn: maxCol - 1,
          },
          mode: "wait",
          foreground: true,
        });

        if (!rangeResp?.ok || !rangeResp.result) continue;
        const rData = rangeResp.result as unknown as RustRangeResult;

        if (Array.isArray(rData.cells)) {
          allCells.push(...rData.cells);
        }
        if (Array.isArray(rData.rows)) {
          for (const rp of rData.rows) {
            rowMap.set(rp.row, rp);
          }
        }
        if (Array.isArray(rData.merges) && rData.merges.length > 0 && merges.length === 0) {
          merges = rData.merges;
        }
      }

      rangesBySheetId[sm.id] = {
        cells: allCells,
        rows: Array.from(rowMap.values()),
        merges,
      };
    }

    return rustWorkbookToUniverData(meta, rangesBySheetId, workbookId);
  } finally {
    void xlsxEngineCall({
      version: 1,
      requestId: `close-${Date.now()}`,
      command: "close",
      sessionId: meta.sessionId,
    });
  }
}

export interface RustSaveArchiveParams {
  sourcePath: string;
  targetPath: string;
  replacements: Array<{ name: string; contentPath: string }>;
  removals?: string[];
  additions?: Array<{ name: string; contentPath: string }>;
}

/** Wraps the Rust `xlsx-engine` `save_archive` command for desktop streaming saves. */
export async function callRustSaveArchive(params: RustSaveArchiveParams): Promise<boolean> {
  const resp = await xlsxEngineCall({
    version: 1,
    requestId: `save-archive-${Date.now()}`,
    command: "save_archive",
    sourcePath: params.sourcePath,
    targetPath: params.targetPath,
    replacements: params.replacements,
    removals: params.removals ?? [],
    additions: params.additions ?? [],
  });
  return Boolean(resp?.ok);
}
