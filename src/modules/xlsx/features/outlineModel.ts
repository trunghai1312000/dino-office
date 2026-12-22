/// Pure row/column outline model (Excel "Group") + Univer hide/show bridge
/// ported from GenOffice Sheets (Apache-2.0, zero AI, 100% offline).

import { getCtx, primaryBlock, type SheetsApi } from "@/modules/xlsx/ribbon/sheetCommands";

export interface OutlineEntry {
  level: number;
  collapsed: boolean;
}

export interface OutlineGroup {
  readonly level: number;
  readonly start: number;
  readonly end: number;
  readonly summary: number;
  readonly collapsed: boolean;
  readonly folded: boolean;
}

export interface SheetOutlineState {
  readonly rows: Map<number, OutlineEntry>;
  readonly cols: Map<number, OutlineEntry>;
  summaryBelow: boolean;
  summaryRight: boolean;
  version: number;
}

export const MAX_OUTLINE_LEVEL = 7;

export function createOutlineState(): SheetOutlineState {
  return {
    rows: new Map(),
    cols: new Map(),
    summaryBelow: true,
    summaryRight: true,
    version: 0,
  };
}

export function outlineMaxLevel(entries: ReadonlyMap<number, OutlineEntry>): number {
  let max = 0;
  for (const entry of entries.values()) {
    if (entry.level > max) max = entry.level;
  }
  return Math.min(MAX_OUTLINE_LEVEL, max);
}

function sortedIndices(entries: ReadonlyMap<number, OutlineEntry>): number[] {
  const out: number[] = [];
  for (const [index, entry] of entries) {
    if (entry.level > 0) out.push(index);
  }
  return out.sort((a, b) => a - b);
}

export function outlineGroups(
  entries: ReadonlyMap<number, OutlineEntry>,
  summaryAfter: boolean,
  isHidden: (index: number) => boolean
): OutlineGroup[] {
  const indices = sortedIndices(entries);
  const maxLevel = outlineMaxLevel(entries);
  const groups: OutlineGroup[] = [];
  for (let level = 1; level <= maxLevel; level += 1) {
    let runStart = -1;
    let runEnd = -1;
    const close = () => {
      if (runStart < 0) return;
      let hidden = true;
      for (let i = runStart; i <= runEnd && hidden; i += 1) {
        if (!isHidden(i)) hidden = false;
      }
      const summary = summaryAfter ? runEnd + 1 : runStart - 1;
      groups.push({
        level,
        start: runStart,
        end: runEnd,
        summary,
        collapsed: hidden,
        folded: entries.get(summary)?.collapsed === true,
      });
      runStart = -1;
      runEnd = -1;
    };
    for (const index of indices) {
      const entry = entries.get(index);
      if (!entry || entry.level < level) continue;
      if (runStart < 0) {
        runStart = index;
        runEnd = index;
      } else if (index === runEnd + 1) {
        runEnd = index;
      } else {
        close();
        runStart = index;
        runEnd = index;
      }
    }
    close();
  }
  return groups;
}

export function groupOutlineSelection(
  api: SheetsApi,
  state: SheetOutlineState,
  axis: "row" | "col"
): string | null {
  const block = primaryBlock(api);
  if (!block) return "Hãy chọn các hàng hoặc cột cần nhóm.";
  const map = axis === "row" ? state.rows : state.cols;
  const start = axis === "row" ? block.startRow : block.startColumn;
  const end = axis === "row" ? block.endRow : block.endColumn;
  for (let i = start; i <= end; i += 1) {
    const prev = map.get(i);
    if (prev && prev.level >= MAX_OUTLINE_LEVEL) {
      return `Đã ở mức phân cấp sâu nhất (${MAX_OUTLINE_LEVEL}).`;
    }
  }
  for (let i = start; i <= end; i += 1) {
    const prev = map.get(i);
    map.set(i, { level: (prev?.level ?? 0) + 1, collapsed: false });
  }
  state.version += 1;
  return null;
}

export function ungroupOutlineSelection(
  api: SheetsApi,
  state: SheetOutlineState,
  axis: "row" | "col"
): string | null {
  const ctx = getCtx(api);
  const block = primaryBlock(api);
  if (!ctx || !block) return "Hãy chọn các hàng hoặc cột cần bỏ nhóm.";
  const map = axis === "row" ? state.rows : state.cols;
  const start = axis === "row" ? block.startRow : block.startColumn;
  const end = axis === "row" ? block.endRow : block.endColumn;
  let changed = false;
  for (let i = start; i <= end; i += 1) {
    const prev = map.get(i);
    if (!prev || prev.level <= 0) continue;
    changed = true;
    if (prev.level === 1) map.delete(i);
    else map.set(i, { ...prev, level: prev.level - 1, collapsed: false });
  }
  if (!changed) return "Vùng chọn chưa có nhóm dàn bài nào để bỏ.";
  if (axis === "row") ctx.ws.showRows(start, end - start + 1);
  else ctx.ws.showColumns(start, end - start + 1);
  state.version += 1;
  return null;
}

export function applyOutlineLevel(
  api: SheetsApi,
  state: SheetOutlineState,
  axis: "row" | "col",
  level: number
): void {
  const ctx = getCtx(api);
  if (!ctx) return;
  const map = axis === "row" ? state.rows : state.cols;
  for (const [index, entry] of map.entries()) {
    const shouldHide = entry.level >= level;
    entry.collapsed = shouldHide;
    if (axis === "row") {
      if (shouldHide) ctx.ws.hideRows(index, 1);
      else ctx.ws.showRows(index, 1);
    } else {
      if (shouldHide) ctx.ws.hideColumns(index, 1);
      else ctx.ws.showColumns(index, 1);
    }
  }
  state.version += 1;
}

export function toggleOutlineGroup(
  api: SheetsApi,
  state: SheetOutlineState,
  axis: "row" | "col",
  group: OutlineGroup
): void {
  const ctx = getCtx(api);
  if (!ctx) return;
  const map = axis === "row" ? state.rows : state.cols;
  const hide = !group.collapsed;
  const count = group.end - group.start + 1;
  if (axis === "row") {
    if (hide) ctx.ws.hideRows(group.start, count);
    else ctx.ws.showRows(group.start, count);
  } else {
    if (hide) ctx.ws.hideColumns(group.start, count);
    else ctx.ws.showColumns(group.start, count);
  }
  for (let i = group.start; i <= group.end; i += 1) {
    const entry = map.get(i);
    if (entry) entry.collapsed = hide;
  }
  state.version += 1;
}

export function clearOutline(api: SheetsApi, state: SheetOutlineState): void {
  const ctx = getCtx(api);
  if (ctx) {
    for (const index of state.rows.keys()) {
      ctx.ws.showRows(index, 1);
    }
    for (const index of state.cols.keys()) {
      ctx.ws.showColumns(index, 1);
    }
  }
  state.rows.clear();
  state.cols.clear();
  state.version += 1;
}
