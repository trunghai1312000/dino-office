import { useCallback, useEffect, useRef, useState } from "react";
import { BooleanNumber, HorizontalAlign, VerticalAlign, WrapStrategy } from "@univerjs/core";
import { EMPTY_SELECTION_STATS, type SelectionStats } from "@/modules/xlsx/ribbon/ribbonUtils";
import { getCtx, readSelectionStats, type SheetsApi } from "@/modules/xlsx/ribbon/sheetCommands";

export interface SheetState {
  /** A1 address of the active cell */
  address: string;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  fontFamily: string;
  fontSize: number;
  fontColor: string | null;
  fill: string | null;
  hAlign: "left" | "center" | "right" | "other";
  vAlign: "top" | "middle" | "bottom";
  wrap: boolean;
  numberFormat: string;
  merged: boolean;
  filterOn: boolean;
  gridlinesHidden: boolean;
  zoomPercent: number;
  frozenRows: number;
  frozenColumns: number;
  stats: SelectionStats;
  canEdit: boolean;
}

export const DEFAULT_SHEET_STATE: SheetState = {
  address: "A1",
  bold: false,
  italic: false,
  underline: false,
  strike: false,
  fontFamily: "Arial",
  fontSize: 11,
  fontColor: null,
  fill: null,
  hAlign: "other",
  vAlign: "bottom",
  wrap: false,
  numberFormat: "General",
  merged: false,
  filterOn: false,
  gridlinesHidden: false,
  zoomPercent: 100,
  frozenRows: 0,
  frozenColumns: 0,
  stats: EMPTY_SELECTION_STATS,
  canEdit: false,
};

const NOISY_COMMANDS = /(set-scroll|scroll-to|scrollbar|mouse|hover|pointer|viewport|set-activate-cell-edit|edit\.change|editor)/i;

export function readSheetState(api: SheetsApi): SheetState | null {
  const ctx = getCtx(api);
  if (!ctx) return null;
  const cell = ctx.ws.getActiveCell();
  if (!cell) return { ...DEFAULT_SHEET_STATE, canEdit: true };
  const style = cell.getCellStyleData() ?? {};
  const h = style.ht;
  let numberFormat = "General";
  try {
    numberFormat = cell.getNumberFormat() || "General";
  } catch {
    numberFormat = "General";
  }
  let gridlinesHidden = false;
  try {
    gridlinesHidden = ctx.ws.getSheet().getConfig().showGridlines === BooleanNumber.FALSE;
  } catch {
    gridlinesHidden = false;
  }
  let zoomPercent = 100;
  try {
    zoomPercent = Math.round(ctx.ws.getZoom() * 100);
  } catch {
    zoomPercent = 100;
  }
  let stats = EMPTY_SELECTION_STATS;
  try {
    stats = readSelectionStats(api);
  } catch {
    stats = EMPTY_SELECTION_STATS;
  }
  return {
    address: cell.getA1Notation(),
    bold: style.bl === BooleanNumber.TRUE,
    italic: style.it === BooleanNumber.TRUE,
    underline: style.ul?.s === BooleanNumber.TRUE,
    strike: style.st?.s === BooleanNumber.TRUE,
    fontFamily: style.ff || DEFAULT_SHEET_STATE.fontFamily,
    fontSize: style.fs || DEFAULT_SHEET_STATE.fontSize,
    fontColor: style.cl?.rgb ?? null,
    fill: style.bg?.rgb ?? null,
    hAlign:
      h === HorizontalAlign.LEFT
        ? "left"
        : h === HorizontalAlign.CENTER
          ? "center"
          : h === HorizontalAlign.RIGHT
            ? "right"
            : "other",
    vAlign:
      style.vt === VerticalAlign.TOP
        ? "top"
        : style.vt === VerticalAlign.MIDDLE
          ? "middle"
          : "bottom",
    wrap: style.tb === WrapStrategy.WRAP,
    numberFormat,
    merged: cell.isPartOfMerge(),
    filterOn: ctx.ws.getFilter() !== null,
    gridlinesHidden,
    zoomPercent,
    frozenRows: ctx.ws.getFrozenRows(),
    frozenColumns: ctx.ws.getFrozenColumns(),
    stats,
    canEdit: true,
  };
}

function sameStats(a: SelectionStats, b: SelectionStats): boolean {
  return (
    a.count === b.count &&
    a.numericCount === b.numericCount &&
    a.sum === b.sum &&
    a.average === b.average &&
    a.min === b.min &&
    a.max === b.max
  );
}

function sameState(a: SheetState, b: SheetState): boolean {
  for (const key of Object.keys(a) as (keyof SheetState)[]) {
    if (key === "stats") {
      if (!sameStats(a.stats, b.stats)) return false;
      continue;
    }
    if (a[key] !== b[key]) return false;
  }
  return true;
}

/**
 * Mirrors the active cell's formatting into React state. Refreshes are
 * coalesced to one per animation frame and skipped while nothing changed, so
 * the ribbon never re-renders on scroll / mouse noise.
 */
export function useSheetState(api: SheetsApi | null): SheetState {
  const [state, setState] = useState<SheetState>(DEFAULT_SHEET_STATE);
  const rafRef = useRef<number | null>(null);

  const refresh = useCallback(() => {
    if (!api) return;
    try {
      const next = readSheetState(api);
      if (next) setState((prev) => (sameState(prev, next) ? prev : next));
    } catch {
      // the workbook may be mid-disposal; keep the previous echo
    }
  }, [api]);

  useEffect(() => {
    if (!api) return;
    const schedule = () => {
      if (rafRef.current !== null) return;
      rafRef.current = window.requestAnimationFrame(() => {
        rafRef.current = null;
        refresh();
      });
    };
    schedule();
    const sub = api.onCommandExecuted((command) => {
      if (NOISY_COMMANDS.test(command.id)) return;
      schedule();
    });
    return () => {
      sub.dispose();
      if (rafRef.current !== null) {
        window.cancelAnimationFrame(rafRef.current);
        rafRef.current = null;
      }
    };
  }, [api, refresh]);

  return state;
}
