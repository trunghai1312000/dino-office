import * as XLSX from "xlsx";
import { readSpreadsheet } from "@/services/spreadsheetReader";
import {
  BooleanNumber,
  BorderStyleTypes,
  CellValueType,
  HorizontalAlign,
  LocaleType,
  VerticalAlign,
  type ICellData,
  type IColumnData,
  type IObjectMatrixPrimitiveType,
  type IRange,
  type IRowData,
  type IStyleData,
  type IWorkbookData,
  type IWorksheetData,
  type Nullable,
} from "@univerjs/core";
import { importWorkbookWithRustEngineToUniver } from "@/modules/xlsx/xlsxRustClient";

const DEFAULT_ROWS = 100;
const DEFAULT_COLS = 26;

export function createBlankUniverWorkbook(
  id = `wb-${Date.now()}`,
  name = "Bảng tính mới"
): Partial<IWorkbookData> {
  const sheetId = "sheet-1";
  return {
    id,
    name,
    appVersion: "0.25.1",
    locale: LocaleType.VI_VN,
    styles: {},
    sheetOrder: [sheetId],
    sheets: {
      [sheetId]: {
        id: sheetId,
        name: "Trang tính 1",
        tabColor: "",
        hidden: BooleanNumber.FALSE,
        rowCount: DEFAULT_ROWS,
        columnCount: DEFAULT_COLS,
        defaultRowHeight: 24,
        defaultColumnWidth: 88,
        showGridlines: BooleanNumber.TRUE,
        cellData: {},
        rowData: {},
        columnData: {},
        mergeData: [],
      },
    },
  };
}

export function createStarterUniverWorkbook(
  templateId?: string,
  id = `wb-${Date.now()}`
): Partial<IWorkbookData> {
  if (templateId !== "xlsx-du-toan") {
    return createBlankUniverWorkbook(id);
  }

  const thinBorder = {
    t: { s: BorderStyleTypes.THIN, cl: { rgb: "#CBD5E1" } },
    b: { s: BorderStyleTypes.THIN, cl: { rgb: "#CBD5E1" } },
    l: { s: BorderStyleTypes.THIN, cl: { rgb: "#CBD5E1" } },
    r: { s: BorderStyleTypes.THIN, cl: { rgb: "#CBD5E1" } },
  };

  const styles: Record<string, IStyleData> = {
    banner: {
      ff: "Be Vietnam Pro",
      fs: 13,
      bl: BooleanNumber.TRUE,
      bg: { rgb: "#065F46" },
      cl: { rgb: "#FFFFFF" },
      ht: HorizontalAlign.CENTER,
      vt: VerticalAlign.MIDDLE,
    },
    hdrCenter: {
      ff: "Be Vietnam Pro",
      fs: 10,
      bl: BooleanNumber.TRUE,
      bg: { rgb: "#ECFDF5" },
      cl: { rgb: "#065F46" },
      ht: HorizontalAlign.CENTER,
      vt: VerticalAlign.MIDDLE,
      bd: thinBorder,
    },
    hdrLeft: {
      ff: "Be Vietnam Pro",
      fs: 10,
      bl: BooleanNumber.TRUE,
      bg: { rgb: "#ECFDF5" },
      cl: { rgb: "#065F46" },
      ht: HorizontalAlign.LEFT,
      vt: VerticalAlign.MIDDLE,
      bd: thinBorder,
    },
    hdrRight: {
      ff: "Be Vietnam Pro",
      fs: 10,
      bl: BooleanNumber.TRUE,
      bg: { rgb: "#ECFDF5" },
      cl: { rgb: "#065F46" },
      ht: HorizontalAlign.RIGHT,
      vt: VerticalAlign.MIDDLE,
      bd: thinBorder,
    },
    cellCenter: {
      ht: HorizontalAlign.CENTER,
      vt: VerticalAlign.MIDDLE,
      bd: thinBorder,
    },
    cellLeft: {
      ht: HorizontalAlign.LEFT,
      vt: VerticalAlign.MIDDLE,
      bd: thinBorder,
    },
    cellNum: {
      ht: HorizontalAlign.RIGHT,
      vt: VerticalAlign.MIDDLE,
      n: { pattern: "#,##0" },
      bd: thinBorder,
    },
    cellVnd: {
      ht: HorizontalAlign.RIGHT,
      vt: VerticalAlign.MIDDLE,
      n: { pattern: '#,##0" ₫"' },
      bd: thinBorder,
    },
    totalBg: {
      bg: { rgb: "#F8FAFC" },
      vt: VerticalAlign.MIDDLE,
      bd: thinBorder,
    },
    totalLabel: {
      bl: BooleanNumber.TRUE,
      bg: { rgb: "#F8FAFC" },
      ht: HorizontalAlign.RIGHT,
      vt: VerticalAlign.MIDDLE,
      bd: thinBorder,
    },
    totalNum: {
      bl: BooleanNumber.TRUE,
      bg: { rgb: "#F8FAFC" },
      ht: HorizontalAlign.RIGHT,
      vt: VerticalAlign.MIDDLE,
      n: { pattern: "#,##0" },
      bd: thinBorder,
    },
    totalVnd: {
      bl: BooleanNumber.TRUE,
      bg: { rgb: "#EFF6FF" },
      cl: { rgb: "#1D4ED8" },
      ht: HorizontalAlign.RIGHT,
      vt: VerticalAlign.MIDDLE,
      n: { pattern: '#,##0" ₫"' },
      bd: thinBorder,
    },
    totalNote: {
      it: BooleanNumber.TRUE,
      bg: { rgb: "#F8FAFC" },
      vt: VerticalAlign.MIDDLE,
      bd: thinBorder,
    },
    noteLabel: {
      bl: BooleanNumber.TRUE,
      vt: VerticalAlign.MIDDLE,
    },
    noteVnd: {
      bl: BooleanNumber.TRUE,
      cl: { rgb: "#1D4ED8" },
      n: { pattern: '#,##0" ₫"' },
      vt: VerticalAlign.MIDDLE,
    },
  };

  const mainSheetId = "sheet-du-toan";
  const noteSheetId = "sheet-ghi-chu";

  const mainSheet: Partial<IWorksheetData> = {
    id: mainSheetId,
    name: "Dự toán kinh phí",
    tabColor: "#065F46",
    hidden: BooleanNumber.FALSE,
    rowCount: 80,
    columnCount: 20,
    defaultRowHeight: 24,
    defaultColumnWidth: 100,
    showGridlines: BooleanNumber.TRUE,
    freeze: {
      startRow: 2,
      startColumn: 0,
      ySplit: 2,
      xSplit: 0,
    },
    mergeData: [{ startRow: 0, startColumn: 0, endRow: 0, endColumn: 6 }],
    rowData: {
      0: { h: 34, ah: 34 },
      1: { h: 28, ah: 28 },
      6: { h: 28, ah: 28 },
    },
    columnData: {
      0: { w: 56 },
      1: { w: 280 },
      2: { w: 100 },
      3: { w: 96 },
      4: { w: 145 },
      5: { w: 165 },
      6: { w: 190 },
    },
    cellData: {
      0: {
        0: { v: "BẢNG DỰ TOÁN KINH PHÍ THỰC HIỆN", t: CellValueType.STRING, s: "banner" },
      },
      1: {
        0: { v: "STT", t: CellValueType.STRING, s: "hdrCenter" },
        1: { v: "Nội dung hạng mục", t: CellValueType.STRING, s: "hdrLeft" },
        2: { v: "Đơn vị tính", t: CellValueType.STRING, s: "hdrCenter" },
        3: { v: "Số lượng", t: CellValueType.STRING, s: "hdrRight" },
        4: { v: "Đơn giá (VNĐ)", t: CellValueType.STRING, s: "hdrRight" },
        5: { v: "Thành tiền (VNĐ)", t: CellValueType.STRING, s: "hdrRight" },
        6: { v: "Ghi chú", t: CellValueType.STRING, s: "hdrLeft" },
      },
      2: {
        0: { v: 1, t: CellValueType.NUMBER, s: "cellCenter" },
        1: { v: "Máy tính để bàn văn phòng (RAM 16GB)", t: CellValueType.STRING, s: "cellLeft" },
        2: { v: "Bộ", t: CellValueType.STRING, s: "cellCenter" },
        3: { v: 3, t: CellValueType.NUMBER, s: "cellNum" },
        4: { v: 14500000, t: CellValueType.NUMBER, s: "cellVnd" },
        5: { f: "=D3*E3", v: 43500000, t: CellValueType.NUMBER, s: "cellVnd" },
        6: { v: "Trang bị đội nghiệp vụ", t: CellValueType.STRING, s: "cellLeft" },
      },
      3: {
        0: { v: 2, t: CellValueType.NUMBER, s: "cellCenter" },
        1: { v: "Máy in laser đen trắng 2 mặt", t: CellValueType.STRING, s: "cellLeft" },
        2: { v: "Chiếc", t: CellValueType.STRING, s: "cellCenter" },
        3: { v: 1, t: CellValueType.NUMBER, s: "cellNum" },
        4: { v: 6200000, t: CellValueType.NUMBER, s: "cellVnd" },
        5: { f: "=D4*E4", v: 6200000, t: CellValueType.NUMBER, s: "cellVnd" },
        6: { v: "Dùng chung phòng", t: CellValueType.STRING, s: "cellLeft" },
      },
      4: {
        0: { v: 3, t: CellValueType.NUMBER, s: "cellCenter" },
        1: { v: "Giấy in A4 định lượng 70gsm", t: CellValueType.STRING, s: "cellLeft" },
        2: { v: "Thùng", t: CellValueType.STRING, s: "cellCenter" },
        3: { v: 10, t: CellValueType.NUMBER, s: "cellNum" },
        4: { v: 320000, t: CellValueType.NUMBER, s: "cellVnd" },
        5: { f: "=D5*E5", v: 3200000, t: CellValueType.NUMBER, s: "cellVnd" },
        6: { v: "Dự trữ quý", t: CellValueType.STRING, s: "cellLeft" },
      },
      5: {
        0: { v: 4, t: CellValueType.NUMBER, s: "cellCenter" },
        1: { v: "Thiết bị lưu trữ USB bảo mật", t: CellValueType.STRING, s: "cellLeft" },
        2: { v: "Chiếc", t: CellValueType.STRING, s: "cellCenter" },
        3: { v: 5, t: CellValueType.NUMBER, s: "cellNum" },
        4: { v: 450000, t: CellValueType.NUMBER, s: "cellVnd" },
        5: { f: "=D6*E6", v: 2250000, t: CellValueType.NUMBER, s: "cellVnd" },
        6: { v: "Phục vụ lưu trữ offline", t: CellValueType.STRING, s: "cellLeft" },
      },
      6: {
        0: { s: "totalBg" },
        1: { v: "TỔNG CỘNG KINH PHÍ", t: CellValueType.STRING, s: "totalLabel" },
        2: { s: "totalBg" },
        3: { f: "=SUM(D3:D6)", v: 19, t: CellValueType.NUMBER, s: "totalNum" },
        4: { s: "totalBg" },
        5: { f: "=SUM(F3:F6)", v: 55150000, t: CellValueType.NUMBER, s: "totalVnd" },
        6: { v: "Đã gồm thuế VAT", t: CellValueType.STRING, s: "totalNote" },
      },
    },
  };

  const noteSheet: Partial<IWorksheetData> = {
    id: noteSheetId,
    name: "Ghi chú",
    tabColor: "",
    hidden: BooleanNumber.FALSE,
    rowCount: 40,
    columnCount: 16,
    defaultRowHeight: 24,
    defaultColumnWidth: 100,
    showGridlines: BooleanNumber.TRUE,
    columnData: {
      0: { w: 220 },
      1: { w: 170 },
    },
    cellData: {
      0: {
        0: { v: "Tổng kinh phí tham chiếu:", t: CellValueType.STRING, s: "noteLabel" },
        1: { f: "='Dự toán kinh phí'!F7", v: 55150000, t: CellValueType.NUMBER, s: "noteVnd" },
      },
    },
    rowData: {},
    mergeData: [],
  };

  return {
    id,
    name: "Dự toán kinh phí",
    appVersion: "0.25.1",
    locale: LocaleType.VI_VN,
    styles,
    sheetOrder: [mainSheetId, noteSheetId],
    sheets: {
      [mainSheetId]: mainSheet,
      [noteSheetId]: noteSheet,
    },
  };
}

/**
 * Fallback importer using SheetJS when the Rust `xlsx-engine` is unavailable
 * (e.g., browser preview or unit tests).
 */
export function importXlsxBytesToUniverData(
  bytes: Uint8Array,
  name = "Bảng tính"
): Partial<IWorkbookData> {
  const wb = readSpreadsheet(XLSX, bytes, {
    cellFormula: true,
    cellNF: true,
    cellStyles: true,
  });

  if (!wb.SheetNames || wb.SheetNames.length === 0) {
    return createBlankUniverWorkbook(undefined, name);
  }

  const sheetOrder: string[] = [];
  const sheets: Record<string, Partial<IWorksheetData>> = {};

  wb.SheetNames.forEach((sheetName, idx) => {
    const sheetId = `sheet-${idx + 1}`;
    sheetOrder.push(sheetId);

    const ws = wb.Sheets[sheetName];
    const cellData: IObjectMatrixPrimitiveType<ICellData> = {};
    const columnData: Record<number, Partial<IColumnData>> = {};
    const rowData: Record<number, Partial<IRowData>> = {};
    let mergeData: IRange[] = [];

    let maxRow = 0;
    let maxCol = 0;

    if (ws) {
      if (ws["!ref"]) {
        const ref = XLSX.utils.decode_range(ws["!ref"]);
        maxRow = Math.max(maxRow, ref.e.r + 1);
        maxCol = Math.max(maxCol, ref.e.c + 1);
      }

      if (Array.isArray(ws["!merges"])) {
        mergeData = ws["!merges"].map((m) => ({
          startRow: m.s.r,
          startColumn: m.s.c,
          endRow: m.e.r,
          endColumn: m.e.c,
        }));
      }

      if (Array.isArray(ws["!cols"])) {
        ws["!cols"].forEach((col, cIdx) => {
          if (!col) return;
          const entry: Partial<IColumnData> = {};
          if (typeof col.wpx === "number" && col.wpx > 0) {
            entry.w = Math.round(col.wpx);
          } else if (typeof col.wch === "number" && col.wch > 0) {
            entry.w = Math.round(col.wch * 7 + 5);
          }
          if (col.hidden) entry.hd = BooleanNumber.TRUE;
          if (entry.w !== undefined || entry.hd !== undefined) {
            columnData[cIdx] = entry;
          }
        });
      }

      if (Array.isArray(ws["!rows"])) {
        ws["!rows"].forEach((row, rIdx) => {
          if (!row) return;
          const entry: Partial<IRowData> = {};
          if (typeof row.hpx === "number" && row.hpx > 0) {
            entry.h = Math.round(row.hpx);
            entry.ah = entry.h;
          } else if (typeof row.hpt === "number" && row.hpt > 0) {
            entry.h = Math.round((row.hpt * 96) / 72);
            entry.ah = entry.h;
          }
          if (row.hidden) entry.hd = BooleanNumber.TRUE;
          if (entry.h !== undefined || entry.hd !== undefined) {
            rowData[rIdx] = entry;
          }
        });
      }

      for (const [key, rawCell] of Object.entries(ws)) {
        if (key.startsWith("!")) continue;
        const pos = XLSX.utils.decode_cell(key);
        const cObj = rawCell as XLSX.CellObject;
        if (!cObj) continue;

        const cell: ICellData = {};
        if (typeof cObj.f === "string" && cObj.f.length > 0) {
          cell.f = cObj.f.startsWith("=") ? cObj.f : `=${cObj.f}`;
        }
        if (cObj.v !== undefined && cObj.v !== null) {
          if (cObj.t === "n" || typeof cObj.v === "number") {
            cell.v = Number(cObj.v);
            cell.t = CellValueType.NUMBER;
          } else if (cObj.t === "b" || typeof cObj.v === "boolean") {
            cell.v = Boolean(cObj.v);
            cell.t = CellValueType.BOOLEAN;
          } else {
            cell.v = String(cObj.v);
            cell.t = CellValueType.STRING;
          }
        }
        if (typeof cObj.z === "string" && cObj.z.length > 0 && cObj.z !== "General") {
          cell.s = { n: { pattern: cObj.z } };
        }

        if (cell.f !== undefined || cell.v !== undefined || cell.s !== undefined) {
          if (!cellData[pos.r]) cellData[pos.r] = {};
          cellData[pos.r][pos.c] = cell;
          if (pos.r + 1 > maxRow) maxRow = pos.r + 1;
          if (pos.c + 1 > maxCol) maxCol = pos.c + 1;
        }
      }
    }

    sheets[sheetId] = {
      id: sheetId,
      name: sheetName,
      tabColor: "",
      hidden: BooleanNumber.FALSE,
      rowCount: Math.max(DEFAULT_ROWS, maxRow + 50),
      columnCount: Math.max(DEFAULT_COLS, maxCol + 10),
      defaultRowHeight: 24,
      defaultColumnWidth: 88,
      showGridlines: BooleanNumber.TRUE,
      cellData,
      rowData,
      columnData,
      mergeData,
    };
  });

  return {
    id: `wb-${Date.now()}`,
    name,
    appVersion: "0.25.1",
    locale: LocaleType.VI_VN,
    styles: {},
    sheetOrder,
    sheets,
  };
}

export async function importSpreadsheetForUniver(
  filePath: string,
  bytes: Uint8Array,
  name?: string
): Promise<{ workbookData: Partial<IWorkbookData>; engineLabel: string }> {
  try {
    const rustData = await importWorkbookWithRustEngineToUniver(filePath);
    if (rustData && rustData.sheetOrder && rustData.sheetOrder.length > 0) {
      return {
        workbookData: rustData,
        engineLabel: "Rust IronCalc",
      };
    }
  } catch {
    // Graceful fallback to SheetJS
  }

  return {
    workbookData: importXlsxBytesToUniverData(bytes, name),
    engineLabel: "SheetJS Offline",
  };
}

function resolveStyle(
  styleRef: ICellData["s"],
  stylesMap: Record<string, Nullable<IStyleData>>
): IStyleData | null {
  if (!styleRef) return null;
  if (typeof styleRef === "string") return stylesMap[styleRef] || null;
  return styleRef;
}

export function exportUniverDataToXlsxBytes(
  data: Partial<IWorkbookData>
): Uint8Array {
  const wb = XLSX.utils.book_new();
  const sheetsMap = data.sheets ?? {};
  const stylesMap = data.styles ?? {};
  const order =
    data.sheetOrder && data.sheetOrder.length > 0
      ? data.sheetOrder
      : Object.keys(sheetsMap);

  const usedNames = new Set<string>();

  for (const sheetId of order) {
    const sheet = sheetsMap[sheetId];
    if (!sheet) continue;

    const ws: XLSX.WorkSheet = {};
    let maxRow = 0;
    let maxCol = 0;
    let hasCells = false;

    const cellMatrix = sheet.cellData ?? {};
    for (const [rStr, rowObj] of Object.entries(cellMatrix)) {
      const r = Number(rStr);
      if (!Number.isFinite(r) || !rowObj) continue;

      for (const [cStr, rawCell] of Object.entries(rowObj)) {
        const c = Number(cStr);
        const cell = rawCell as Nullable<ICellData>;
        if (!Number.isFinite(c) || !cell) continue;

        const hasFormula = typeof cell.f === "string" && cell.f.length > 0;
        const hasValue = cell.v !== undefined && cell.v !== null;
        const resolvedStyle = resolveStyle(cell.s, stylesMap);
        const numfmt = resolvedStyle?.n?.pattern;

        if (!hasFormula && !hasValue && !numfmt) continue;

        const cellObj: XLSX.CellObject = { t: "s", v: "" };
        if (hasFormula) {
          cellObj.f = cell.f!.startsWith("=") ? cell.f!.slice(1) : cell.f!;
        }
        if (hasValue) {
          if (typeof cell.v === "number" || cell.t === CellValueType.NUMBER) {
            const num = Number(cell.v);
            if (Number.isFinite(num)) {
              cellObj.t = "n";
              cellObj.v = num;
            } else {
              cellObj.t = "s";
              cellObj.v = String(cell.v);
            }
          } else if (typeof cell.v === "boolean" || cell.t === CellValueType.BOOLEAN) {
            cellObj.t = "b";
            cellObj.v = Boolean(cell.v);
          } else {
            cellObj.t = "s";
            cellObj.v = String(cell.v);
          }
        } else if (hasFormula) {
          cellObj.t = "n";
          cellObj.v = 0;
        }
        if (numfmt) {
          cellObj.z = numfmt;
        }

        ws[XLSX.utils.encode_cell({ r, c })] = cellObj;
        hasCells = true;
        if (r > maxRow) maxRow = r;
        if (c > maxCol) maxCol = c;
      }
    }

    if (Array.isArray(sheet.mergeData) && sheet.mergeData.length > 0) {
      ws["!merges"] = sheet.mergeData.map((m) => {
        if (m.endRow > maxRow) maxRow = m.endRow;
        if (m.endColumn > maxCol) maxCol = m.endColumn;
        hasCells = true;
        return {
          s: { r: m.startRow, c: m.startColumn },
          e: { r: m.endRow, c: m.endColumn },
        };
      });
    }

    if (sheet.columnData) {
      const cols: XLSX.ColInfo[] = [];
      for (const [cStr, colInfo] of Object.entries(sheet.columnData)) {
        const c = Number(cStr);
        if (!Number.isFinite(c) || !colInfo) continue;
        const entry: XLSX.ColInfo = {};
        if (typeof colInfo.w === "number" && colInfo.w > 0) {
          entry.wpx = Math.round(colInfo.w);
          entry.wch = Number(((colInfo.w - 5) / 7).toFixed(2));
        }
        if (colInfo.hd === BooleanNumber.TRUE) {
          entry.hidden = true;
        }
        if (entry.wpx !== undefined || entry.hidden) {
          cols[c] = entry;
          if (c > maxCol) maxCol = c;
        }
      }
      if (cols.length > 0) ws["!cols"] = cols;
    }

    if (sheet.rowData) {
      const rows: XLSX.RowInfo[] = [];
      for (const [rStr, rowInfo] of Object.entries(sheet.rowData)) {
        const r = Number(rStr);
        if (!Number.isFinite(r) || !rowInfo) continue;
        const entry: XLSX.RowInfo = {};
        if (typeof rowInfo.h === "number" && rowInfo.h > 0) {
          entry.hpx = Math.round(rowInfo.h);
          entry.hpt = Number(((rowInfo.h * 72) / 96).toFixed(2));
        }
        if (rowInfo.hd === BooleanNumber.TRUE) {
          entry.hidden = true;
        }
        if (entry.hpx !== undefined || entry.hidden) {
          rows[r] = entry;
          if (r > maxRow) maxRow = r;
        }
      }
      if (rows.length > 0) ws["!rows"] = rows;
    }

    if (hasCells) {
      ws["!ref"] = XLSX.utils.encode_range({
        s: { r: 0, c: 0 },
        e: { r: maxRow, c: maxCol },
      });
    }

    const baseName = (sheet.name || "Sheet").slice(0, 31).replace(/[\\/?*[\]:]/g, "_");
    let finalName = baseName || "Sheet";
    let suffix = 1;
    while (usedNames.has(finalName)) {
      const tag = ` (${suffix++})`;
      finalName = `${baseName.slice(0, 31 - tag.length)}${tag}`;
    }
    usedNames.add(finalName);

    XLSX.utils.book_append_sheet(wb, ws, finalName);
  }

  if (wb.SheetNames.length === 0) {
    XLSX.utils.book_append_sheet(wb, {}, "Trang tính 1");
  }

  return new Uint8Array(XLSX.write(wb, { type: "array", bookType: "xlsx" }));
}

function escapeCsvField(val: string): string {
  if (val.includes(",") || val.includes('"') || val.includes("\n") || val.includes("\r")) {
    return `"${val.replace(/"/g, '""')}"`;
  }
  return val;
}

export function exportUniverSheetToCsv(
  data: Partial<IWorkbookData>,
  sheetId?: string
): string {
  const sheetsMap = data.sheets ?? {};
  const targetId =
    (sheetId && sheetsMap[sheetId] ? sheetId : undefined) ??
    data.sheetOrder?.[0] ??
    Object.keys(sheetsMap)[0];
  const sheet = targetId ? sheetsMap[targetId] : undefined;
  if (!sheet?.cellData) return "\uFEFF";

  let maxRow = -1;
  let maxCol = -1;
  for (const [rStr, rowObj] of Object.entries(sheet.cellData)) {
    const r = Number(rStr);
    if (!Number.isFinite(r) || !rowObj) continue;
    for (const [cStr, rawCell] of Object.entries(rowObj)) {
      const c = Number(cStr);
      const cell = rawCell as Nullable<ICellData>;
      if (!Number.isFinite(c) || !cell) continue;
      if (cell.v === undefined || cell.v === null) continue;
      if (r > maxRow) maxRow = r;
      if (c > maxCol) maxCol = c;
    }
  }

  if (maxRow < 0 || maxCol < 0) return "\uFEFF";

  const lines: string[] = [];
  for (let r = 0; r <= maxRow; r++) {
    const rowObj = sheet.cellData[r];
    const rowValues: string[] = [];
    for (let c = 0; c <= maxCol; c++) {
      const raw = rowObj?.[c]?.v;
      rowValues.push(raw === undefined || raw === null ? "" : escapeCsvField(String(raw)));
    }
    lines.push(rowValues.join(","));
  }
  return `\uFEFF${lines.join("\r\n")}`;
}
