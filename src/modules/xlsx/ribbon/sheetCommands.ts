import {
  BorderStyleTypes,
  BorderType,
  HorizontalAlign,
  VerticalAlign,
  type IRange,
} from "@univerjs/core";
import type { FUniver } from "@univerjs/core/lib/facade";
import {
  CELL_STYLE_PRESETS,
  EMPTY_SELECTION_STATS,
  SHEET_THEMES,
  computeSelectionStats,
  planAutoSum,
  type AutoFunction,
  type CellBlock,
  type SelectionStats,
} from "@/modules/xlsx/ribbon/ribbonUtils";

export type SheetsApi = FUniver;
type Workbook = NonNullable<ReturnType<FUniver["getActiveWorkbook"]>>;
type Worksheet = ReturnType<Workbook["getActiveSheet"]>;
type SheetRange = NonNullable<ReturnType<Workbook["getActiveRange"]>>;

export interface SheetCtx {
  wb: Workbook;
  ws: Worksheet;
}

export function getCtx(api: SheetsApi | null | undefined): SheetCtx | null {
  const wb = api?.getActiveWorkbook();
  if (!wb) return null;
  return { wb, ws: wb.getActiveSheet() };
}

/** Every selected range (Ctrl/Shift multi-selection aware), else the active one. */
export function selectedRanges(api: SheetsApi): SheetRange[] {
  const ctx = getCtx(api);
  if (!ctx) return [];
  const list = ctx.ws.getSelection()?.getActiveRangeList() ?? [];
  if (list.length > 0) return list;
  const active = ctx.wb.getActiveRange();
  return active ? [active] : [];
}

function eachRange(api: SheetsApi, fn: (range: SheetRange) => unknown): boolean {
  const ranges = selectedRanges(api);
  if (ranges.length === 0) return false;
  for (const r of ranges) fn(r);
  return true;
}

export function primaryBlock(api: SheetsApi): CellBlock | null {
  const r = selectedRanges(api)[0];
  if (!r) return null;
  const b: IRange = r.getRange();
  return {
    startRow: b.startRow,
    endRow: b.endRow,
    startColumn: b.startColumn,
    endColumn: b.endColumn,
  };
}

/* ------------------------------- history ---------------------------------- */

export const undo = (api: SheetsApi) => api.undo();
export const redo = (api: SheetsApi) => api.redo();

/* ------------------------------ clipboard --------------------------------- */

export type PasteKind = "all" | "value" | "format" | "col-width" | "besides-border" | "formula";

const PASTE_COMMANDS: Record<PasteKind, string> = {
  all: "sheet.command.paste",
  value: "sheet.command.paste-value",
  format: "sheet.command.paste-format",
  "col-width": "sheet.command.paste-col-width",
  "besides-border": "sheet.command.paste-besides-border",
  formula: "sheet.command.paste-formula",
};

export const copy = (api: SheetsApi) => api.executeCommand("sheet.command.copy");
export const cut = (api: SheetsApi) => api.executeCommand("sheet.command.cut");
export const paste = (api: SheetsApi, kind: PasteKind = "all") =>
  api.executeCommand(PASTE_COMMANDS[kind]);

export const formatPainter = (api: SheetsApi, infinite: boolean) =>
  api.executeCommand(
    infinite
      ? "sheet.command.set-infinite-format-painter"
      : "sheet.command.set-once-format-painter"
  );

/* -------------------------------- font ------------------------------------ */

export function setFontFamily(api: SheetsApi, family: string): boolean {
  const name = family.trim();
  if (!name) return false;
  return eachRange(api, (r) => r.setFontFamily(name));
}

export function setFontSize(api: SheetsApi, size: number): boolean {
  if (!Number.isFinite(size) || size < 1 || size > 409) return false;
  return eachRange(api, (r) => r.setFontSize(size));
}

export function toggleBold(api: SheetsApi, active: boolean): boolean {
  return eachRange(api, (r) => r.setFontWeight(active ? "normal" : "bold"));
}
export function toggleItalic(api: SheetsApi, active: boolean): boolean {
  return eachRange(api, (r) => r.setFontStyle(active ? "normal" : "italic"));
}
export function toggleUnderline(api: SheetsApi, active: boolean): boolean {
  return eachRange(api, (r) => r.setFontLine(active ? "none" : "underline"));
}
export function toggleStrike(api: SheetsApi, active: boolean): boolean {
  return eachRange(api, (r) => r.setFontLine(active ? "none" : "line-through"));
}

/** `null` resets to the automatic (black) colour. */
export function setFontColor(api: SheetsApi, hex: string | null): boolean {
  return eachRange(api, (r) => r.setFontColor(hex));
}

/** `null` removes the fill. */
export function setFill(api: SheetsApi, hex: string | null): boolean {
  return eachRange(api, (r) => r.setBackground(hex ?? ""));
}

/* ------------------------------- borders ---------------------------------- */

export type BorderKind =
  | "all"
  | "outer"
  | "thick-outer"
  | "top"
  | "bottom"
  | "left"
  | "right"
  | "none";

export function setBorders(
  api: SheetsApi,
  kind: BorderKind,
  color = "#000000",
  styleOverride?: BorderStyleTypes
): boolean {
  const map: Record<BorderKind, [BorderType, BorderStyleTypes]> = {
    all: [BorderType.ALL, BorderStyleTypes.THIN],
    outer: [BorderType.OUTSIDE, BorderStyleTypes.THIN],
    "thick-outer": [BorderType.OUTSIDE, BorderStyleTypes.THICK],
    top: [BorderType.TOP, BorderStyleTypes.THIN],
    bottom: [BorderType.BOTTOM, BorderStyleTypes.THIN],
    left: [BorderType.LEFT, BorderStyleTypes.THIN],
    right: [BorderType.RIGHT, BorderStyleTypes.THIN],
    none: [BorderType.NONE, BorderStyleTypes.NONE],
  };
  const [type, baseStyle] = map[kind];
  const style = kind === "none" ? BorderStyleTypes.NONE : (styleOverride ?? baseStyle);
  return eachRange(api, (r) => r.setBorder(type, style, color));
}

/* ----------------------------- alignment ---------------------------------- */

export type HAlign = "left" | "center" | "right";
export type VAlign = "top" | "middle" | "bottom";

export function setHorizontalAlign(api: SheetsApi, align: HAlign) {
  const value =
    align === "left"
      ? HorizontalAlign.LEFT
      : align === "center"
        ? HorizontalAlign.CENTER
        : HorizontalAlign.RIGHT;
  return api.executeCommand("sheet.command.set-horizontal-text-align", { value });
}

export function setVerticalAlign(api: SheetsApi, align: VAlign) {
  const value =
    align === "top"
      ? VerticalAlign.TOP
      : align === "middle"
        ? VerticalAlign.MIDDLE
        : VerticalAlign.BOTTOM;
  return api.executeCommand("sheet.command.set-vertical-text-align", { value });
}

export function setWrap(api: SheetsApi, wrap: boolean): boolean {
  return eachRange(api, (r) => r.setWrap(wrap));
}

export function setRotation(api: SheetsApi, degrees: number): boolean {
  return eachRange(api, (r) => r.setTextRotation(degrees));
}

export type MergeKind = "center" | "across" | "all" | "unmerge";

export function mergeCells(api: SheetsApi, kind: MergeKind): boolean {
  return eachRange(api, (r) => {
    if (kind === "unmerge") r.breakApart();
    else if (kind === "across") r.mergeAcross();
    else {
      r.merge();
      if (kind === "center") r.setHorizontalAlignment("center");
    }
  });
}

/* ------------------------------ numbers ----------------------------------- */

export function setNumberFormat(api: SheetsApi, pattern: string): boolean {
  return eachRange(api, (r) => r.setNumberFormat(pattern));
}

export const changeDecimals = (api: SheetsApi, delta: 1 | -1) =>
  api.executeCommand(
    delta > 0
      ? "sheet.command.numfmt.add.decimal.command"
      : "sheet.command.numfmt.subtract.decimal.command"
  );

/* ------------------------------- styles ----------------------------------- */

export function applyCellStyle(api: SheetsApi, presetId: string): boolean {
  const preset = CELL_STYLE_PRESETS.find((p) => p.id === presetId);
  if (!preset) return false;
  return eachRange(api, (r) => {
    if (preset.background) r.setBackground(preset.background);
    if (preset.color) r.setFontColor(preset.color);
    if (preset.bold) r.setFontWeight("bold");
    if (preset.fontSize) r.setFontSize(preset.fontSize);
  });
}

export const openConditionalFormatting = (api: SheetsApi) =>
  api.executeCommand("sheet.operation.open.conditional.formatting.panel");

export async function formatAsTable(api: SheetsApi): Promise<"ok" | "no-selection" | "failed"> {
  const ctx = getCtx(api);
  const block = primaryBlock(api);
  if (!ctx || !block) return "no-selection";
  const existing = ctx.ws.getSubTableInfos?.() ?? [];
  const name = `Bang${existing.length + 1}`;
  try {
    const res = await ctx.ws.addTable(name, block);
    return res === false ? "failed" : "ok";
  } catch {
    return "failed";
  }
}

/* -------------------------------- cells ----------------------------------- */

export type CellsMode = "row" | "col";

export function insertCells(api: SheetsApi, mode: CellsMode): boolean {
  const ctx = getCtx(api);
  const b = primaryBlock(api);
  if (!ctx || !b) return false;
  if (mode === "row") ctx.ws.insertRowsBefore(b.startRow, b.endRow - b.startRow + 1);
  else ctx.ws.insertColumnsBefore(b.startColumn, b.endColumn - b.startColumn + 1);
  return true;
}

export function deleteCells(api: SheetsApi, mode: CellsMode): boolean {
  const ctx = getCtx(api);
  const b = primaryBlock(api);
  if (!ctx || !b) return false;
  if (mode === "row") ctx.ws.deleteRows(b.startRow, b.endRow - b.startRow + 1);
  else ctx.ws.deleteColumns(b.startColumn, b.endColumn - b.startColumn + 1);
  return true;
}

export function insertShiftingCells(api: SheetsApi, dimension: "rows" | "columns"): boolean {
  const r = selectedRanges(api)[0];
  if (!r) return false;
  r.insertCells(
    dimension === "rows" ? api.Enum.Dimension.ROWS : api.Enum.Dimension.COLUMNS
  );
  return true;
}

export function setRowHeightPt(api: SheetsApi, points: number): boolean {
  const ctx = getCtx(api);
  const b = primaryBlock(api);
  if (!ctx || !b || !(points > 0)) return false;
  ctx.ws.setRowHeights(b.startRow, b.endRow - b.startRow + 1, Math.round((points * 96) / 72));
  return true;
}

export function setColumnWidthChars(api: SheetsApi, chars: number): boolean {
  const ctx = getCtx(api);
  const b = primaryBlock(api);
  if (!ctx || !b || !(chars > 0)) return false;
  ctx.ws.setColumnWidths(
    b.startColumn,
    b.endColumn - b.startColumn + 1,
    Math.round(chars * 7 + 5)
  );
  return true;
}

export function autoFitRows(api: SheetsApi): boolean {
  const ctx = getCtx(api);
  const b = primaryBlock(api);
  if (!ctx || !b) return false;
  ctx.ws.autoResizeRows(b.startRow, b.endRow - b.startRow + 1);
  return true;
}

export function autoFitColumns(api: SheetsApi): boolean {
  const ctx = getCtx(api);
  const b = primaryBlock(api);
  if (!ctx || !b) return false;
  ctx.ws.autoResizeColumns(b.startColumn, b.endColumn - b.startColumn + 1);
  return true;
}

export function currentRowHeightPt(api: SheetsApi): number | null {
  const ctx = getCtx(api);
  const b = primaryBlock(api);
  if (!ctx || !b) return null;
  return Math.round((ctx.ws.getRowHeight(b.startRow) * 72) / 96);
}

export function currentColumnWidthChars(api: SheetsApi): number | null {
  const ctx = getCtx(api);
  const b = primaryBlock(api);
  if (!ctx || !b) return null;
  return Math.max(1, Math.round((ctx.ws.getColumnWidth(b.startColumn) - 5) / 7));
}

/* ------------------------------- editing ---------------------------------- */

export function autoSum(api: SheetsApi, fn: AutoFunction): boolean {
  const ctx = getCtx(api);
  const block = primaryBlock(api);
  if (!ctx || !block) return false;
  const plan = planAutoSum(fn, block, (row, column) => {
    const v = ctx.ws.getRange(row, column).getValue();
    return typeof v === "number";
  });
  for (const p of plan) {
    ctx.ws.getRange(p.row, p.column).setFormula(p.formula);
  }
  return plan.length > 0;
}

export function fill(api: SheetsApi, direction: "down" | "right") {
  return api.executeCommand(
    direction === "down" ? "sheet.command.copy-down" : "sheet.command.copy-right"
  );
}

export type ClearKind = "all" | "formats" | "contents";

export function clearRange(api: SheetsApi, kind: ClearKind): boolean {
  return eachRange(api, (r) => {
    if (kind === "formats") r.clearFormat();
    else if (kind === "contents") r.clearContent();
    else r.clear();
  });
}

export const sortAscending = (api: SheetsApi) =>
  api.executeCommand("sheet.command.sort-range-asc");
export const sortDescending = (api: SheetsApi) =>
  api.executeCommand("sheet.command.sort-range-desc");
export const sortCustom = (api: SheetsApi) =>
  api.executeCommand("sheet.command.sort-range-custom");
export const toggleFilter = (api: SheetsApi) =>
  api.executeCommand("sheet.command.smart-toggle-filter");
export const clearFilterCriteria = (api: SheetsApi) =>
  api.executeCommand("sheet.command.clear-filter-criteria");
export const reapplyFilter = (api: SheetsApi) =>
  api.executeCommand("sheet.command.re-calc-filter");

export const openFind = (api: SheetsApi) => api.executeCommand("ui.operation.open-find-dialog");
export const openReplace = (api: SheetsApi) =>
  api.executeCommand("ui.operation.open-replace-dialog");
export const openDataValidation = (api: SheetsApi) =>
  api.executeCommand("data-validation.operation.open-validation-panel");
export const toggleCheckbox = (api: SheetsApi) =>
  api.executeCommand("sheet.command.toggle-cell-checkbox");

export function selectReference(api: SheetsApi, block: CellBlock): boolean {
  const ctx = getCtx(api);
  if (!ctx) return false;
  const maxRows = ctx.ws.getMaxRows();
  const maxCols = ctx.ws.getMaxColumns();
  if (block.endRow >= maxRows || block.endColumn >= maxCols) return false;
  const range = ctx.ws.getRange(
    block.startRow,
    block.startColumn,
    block.endRow - block.startRow + 1,
    block.endColumn - block.startColumn + 1
  );
  range.activate();
  ctx.ws.scrollToCell(block.startRow, block.startColumn);
  return true;
}

export function calculateNow(api: SheetsApi): void {
  api.getFormula().executeCalculation();
}

/* ------------------------------- insert ----------------------------------- */

export async function insertPicture(api: SheetsApi, file: File): Promise<boolean> {
  const ctx = getCtx(api);
  if (!ctx) return false;
  const url = await new Promise<string>((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result));
    reader.onerror = () => reject(reader.error);
    reader.readAsDataURL(file);
  });
  const cell = ctx.ws.getActiveCell();
  return ctx.ws.insertImage(url, cell?.getColumn() ?? 0, cell?.getRow() ?? 0);
}

export function addNote(api: SheetsApi): boolean {
  const ctx = getCtx(api);
  const cell = ctx?.ws.getActiveCell();
  if (!ctx || !cell) return false;
  cell.createOrUpdateNote({
    id: `note-${Date.now().toString(36)}`,
    row: cell.getRow(),
    col: cell.getColumn(),
    width: 180,
    height: 90,
    note: "",
    show: true,
  });
  return true;
}

export function deleteNote(api: SheetsApi): boolean {
  return eachRange(api, (r) => r.deleteNote());
}

/* ---------------------------------- view ---------------------------------- */

export function setGridlinesHidden(api: SheetsApi, hidden: boolean): boolean {
  const ctx = getCtx(api);
  if (!ctx) return false;
  ctx.ws.setHiddenGridlines(hidden);
  return true;
}

export function setZoomPercent(api: SheetsApi, percent: number): boolean {
  const ctx = getCtx(api);
  if (!ctx) return false;
  ctx.ws.zoom(percent / 100);
  return true;
}

export type FreezeKind = "top-row" | "first-column" | "selection" | "none";

export function freeze(api: SheetsApi, kind: FreezeKind) {
  const ctx = getCtx(api);
  if (!ctx) return false;
  if (kind === "none") ctx.ws.cancelFreeze();
  else if (kind === "top-row") ctx.ws.setFrozenRows(1);
  else if (kind === "first-column") ctx.ws.setFrozenColumns(1);
  else return api.executeCommand("sheet.command.set-selection-frozen");
  return true;
}

export function setTabColor(api: SheetsApi, hex: string | null): boolean {
  const ctx = getCtx(api);
  if (!ctx) return false;
  ctx.ws.setTabColor(hex ?? "");
  return true;
}

export function hideActiveSheet(api: SheetsApi): boolean {
  const ctx = getCtx(api);
  if (!ctx || ctx.wb.getSheets().length <= 1) return false;
  ctx.ws.hideSheet();
  return true;
}

/* -------------------------- Phase 1A extensions --------------------------- */

export const openInsertFunction = (api: SheetsApi) =>
  api.executeCommand("formula-ui.operation.insert-function");

export function insertFunctionTemplate(api: SheetsApi, fnName: string): boolean {
  const ctx = getCtx(api);
  const cell = ctx?.ws.getActiveCell();
  if (!cell || !fnName.trim()) return false;
  cell.setFormula(`=${fnName.trim().toUpperCase()}()`);
  return true;
}

export const splitTextToColumns = (api: SheetsApi) =>
  api.executeCommand("sheet.command.split-text-to-columns");

export const textToNumber = (api: SheetsApi) =>
  api.executeCommand("sheet.command.text-to-number");

export const clearConditionalFormatting = (
  api: SheetsApi,
  scope: "range" | "sheet"
) =>
  api.executeCommand(
    scope === "range"
      ? "sheet.command.clear-range-conditional-rule"
      : "sheet.command.clear-worksheet-conditional-rule"
  );

export function applySheetTheme(api: SheetsApi, themeId: string): boolean {
  const preset = SHEET_THEMES.find((t) => t.id === themeId);
  const ctx = getCtx(api);
  if (!preset || !ctx) return false;

  const block = primaryBlock(api);
  const target: CellBlock =
    block && (block.endRow > block.startRow || block.endColumn > block.startColumn)
      ? block
      : {
          startRow: 0,
          startColumn: 0,
          endRow: Math.min(39, ctx.ws.getMaxRows() - 1),
          endColumn: Math.min(12, ctx.ws.getMaxColumns() - 1),
        };

  const range = ctx.ws.getRange(
    target.startRow,
    target.startColumn,
    target.endRow - target.startRow + 1,
    target.endColumn - target.startColumn + 1
  );
  range.setFontFamily(preset.fontFamily);

  const headerRow = ctx.ws.getRange(
    target.startRow,
    target.startColumn,
    1,
    target.endColumn - target.startColumn + 1
  );
  headerRow.setBackground(preset.headerBg);
  headerRow.setFontColor(preset.headerFg);
  headerRow.setFontWeight("bold");
  return true;
}

const SELECTION_STATS_CELL_CAP = 4000;

/** Reads values from active selection(s) capped at 4,000 cells to keep UI responsive. */
export function readSelectionStats(api: SheetsApi): SelectionStats {
  const ranges = selectedRanges(api);
  if (ranges.length === 0) return EMPTY_SELECTION_STATS;

  const values: unknown[] = [];
  let remaining = SELECTION_STATS_CELL_CAP;

  for (const r of ranges) {
    if (remaining <= 0) break;
    const b = r.getRange();
    const rowCount = b.endRow - b.startRow + 1;
    const colCount = b.endColumn - b.startColumn + 1;
    const total = rowCount * colCount;
    if (total <= 1 && ranges.length === 1) {
      return EMPTY_SELECTION_STATS;
    }

    const rowsToRead =
      total <= remaining ? rowCount : Math.max(1, Math.floor(remaining / Math.max(1, colCount)));
    const ctx = getCtx(api);
    if (!ctx) break;

    const sliced =
      rowsToRead === rowCount
        ? r
        : ctx.ws.getRange(b.startRow, b.startColumn, rowsToRead, Math.min(colCount, remaining));
    const grid = sliced.getValues();
    for (const row of grid) {
      for (const cellVal of row) {
        if (remaining <= 0) break;
        values.push(cellVal);
        remaining--;
      }
      if (remaining <= 0) break;
    }
  }

  return computeSelectionStats(values);
}
