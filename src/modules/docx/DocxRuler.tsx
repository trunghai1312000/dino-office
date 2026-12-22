import { useEffect, useRef, useState } from "react";
import type { Editor } from "@tiptap/react";
import {
  CM_TO_PX,
  MM_TO_PX,
  PT_TO_PX,
  getPaperDimensionsMm,
  getPaperDimensionsPx,
  type DocxDocumentConfig,
  type TabStopAlign,
  type TabStopDef,
} from "@/modules/docx/types";

interface TableColGuide {
  colIndex: number;
  widthPx: number;
  rightPx: number;
}

interface ActiveTableState {
  tablePos: number;
  tableIndentPx: number;
  tableLeftPx: number;
  tableRightPx: number;
  colGuides: TableColGuide[];
  activeCellLeftPx: number;
  activeCellRightPx: number;
}

interface ActiveDrag {
  kind:
    | "margin-left"
    | "margin-right"
    | "first-line"
    | "hanging"
    | "left-block"
    | "right-indent"
    | "tab-stop"
    | "table-left"
    | "table-col"
    | "table-right";
  startX: number;
  startY: number;
  shiftKey?: boolean;
  origMm?: number;
  origPt?: number;
  origLeftPt?: number;
  tabIndex?: number;
  origTabCm?: number;
  colIndex?: number;
  tablePos?: number;
  origTableIndentPx?: number;
  origColWidths?: number[];
  origTableWidthPx?: number;
}

interface DocxRulerProps {
  editor: Editor | null;
  config: DocxDocumentConfig;
  zoomPercent: number;
  onChangeMargins: (next: DocxDocumentConfig["margins"]) => void;
  onOpenPageSetup: () => void;
  onOpenTabsModal: () => void;
}

function parsePt(raw?: string | null): number {
  if (!raw) return 0;
  const match = raw.match(/(-?[\d.]+)/);
  if (!match) return 0;
  const num = Number(match[1]);
  if (!Number.isFinite(num)) return 0;
  return raw.toLowerCase().includes("px") ? num * 0.75 : num;
}

function readActiveTableState(
  editor: Editor | null,
  leftMarginPx: number
): ActiveTableState | null {
  if (!editor || !editor.isActive("table")) return null;
  try {
    const { $from } = editor.state.selection;
    let tablePos: number | null = null;
    for (let d = $from.depth; d > 0; d--) {
      if ($from.node(d).type.name === "table") {
        tablePos = $from.before(d);
        break;
      }
    }
    if (tablePos === null) return null;

    const tableNode = editor.state.doc.nodeAt(tablePos);
    if (!tableNode || tableNode.type.name !== "table") return null;

    const domNode = editor.view.nodeDOM(tablePos);
    const tableEl =
      domNode instanceof HTMLTableElement
        ? domNode
        : domNode instanceof HTMLElement
          ? domNode.querySelector("table")
          : null;
    const firstRow = tableEl?.querySelector("tr");
    if (!tableEl || !firstRow) return null;

    const tableRect = tableEl.getBoundingClientRect();
    const zoomScale =
      tableEl.offsetWidth > 0 ? tableRect.width / tableEl.offsetWidth : 1;
    const safeScale = zoomScale > 0.1 ? zoomScale : 1;

    const tableIndentPx = Number(tableNode.attrs.tableIndentPx) || 0;
    const sheetEl = tableEl.closest(".vn-docx-print-sheet") as HTMLElement | null;
    const sheetRect = sheetEl?.getBoundingClientRect();

    // Actual left edge of table on the ruler (honors negative tblInd, positive tblInd, AND center/right alignment)
    const tableLeftPx = sheetRect
      ? (tableRect.left - sheetRect.left) / safeScale
      : leftMarginPx + tableIndentPx;

    const cells = Array.from(firstRow.children).filter(
      (el): el is HTMLElement => el.tagName === "TD" || el.tagName === "TH"
    );

    let cursor = tableLeftPx;
    const colGuides: TableColGuide[] = cells.map((cell, idx) => {
      const measuredW = cell.getBoundingClientRect().width / safeScale;
      const widthPx = Math.max(24, Math.round(measuredW));
      const rightPx = cursor + widthPx;
      cursor = rightPx;
      return { colIndex: idx, widthPx, rightPx };
    });

    // Measure active cell boundaries so paragraph indents inside a table align to that cell
    let activeCellLeftPx = tableLeftPx;
    let activeCellRightPx = cursor;
    const domAtPos = editor.view.domAtPos($from.pos).node;
    const domEl =
      domAtPos instanceof HTMLElement ? domAtPos : domAtPos.parentElement;
    const activeCellEl = domEl?.closest("td, th") as HTMLElement | null;
    if (activeCellEl && tableEl.contains(activeCellEl) && sheetRect) {
      const cellRect = activeCellEl.getBoundingClientRect();
      activeCellLeftPx = (cellRect.left - sheetRect.left) / safeScale;
      activeCellRightPx = (cellRect.right - sheetRect.left) / safeScale;
    }

    return {
      tablePos,
      tableIndentPx,
      tableLeftPx,
      tableRightPx: cursor,
      colGuides,
      activeCellLeftPx,
      activeCellRightPx,
    };
  } catch {
    return null;
  }
}

export function DocxRuler({
  editor,
  config,
  zoomPercent,
  onChangeMargins,
  onOpenPageSetup,
  onOpenTabsModal,
}: DocxRulerProps) {
  const [, setTick] = useState(0);
  const [dragTooltip, setDragTooltip] = useState<string | null>(null);
  const [nextTabAlign, setNextTabAlign] = useState<TabStopAlign>("left");
  const dragRef = useRef<ActiveDrag | null>(null);
  const rulerRef = useRef<HTMLDivElement | null>(null);

  const paperMm = getPaperDimensionsMm(
    config.paperSize,
    config.orientation,
    config.customPaperMm
  );
  const paperPx = getPaperDimensionsPx(
    config.paperSize,
    config.orientation,
    config.customPaperMm
  );
  const { margins } = config;

  const marginsRef = useRef(margins);
  marginsRef.current = margins;
  const zoomRef = useRef(zoomPercent);
  zoomRef.current = zoomPercent;
  const paperMmRef = useRef(paperMm);
  paperMmRef.current = paperMm;

  useEffect(() => {
    if (!editor) return;
    const sync = () => setTick((t) => t + 1);
    editor.on("selectionUpdate", sync);
    editor.on("transaction", sync);
    editor.on("update", sync);
    return () => {
      editor.off("selectionUpdate", sync);
      editor.off("transaction", sync);
      editor.off("update", sync);
    };
  }, [editor]);

  const leftMarginPx = margins.left * MM_TO_PX;
  const rightMarginPx = margins.right * MM_TO_PX;
  const printableRightPx = paperPx.width - rightMarginPx;

  const activeTable = readActiveTableState(editor, leftMarginPx);
  const isInTable = activeTable !== null;

  // When cursor is inside a table cell, paragraph indents are relative to THAT cell's edges
  const paraBaseLeftPx = activeTable ? activeTable.activeCellLeftPx : leftMarginPx;
  const paraBaseRightPx = activeTable
    ? activeTable.activeCellRightPx
    : printableRightPx;

  const activeParent = editor?.state.selection.$from.parent;
  const currentMarginLeftPt = parsePt(
    (activeParent?.attrs.marginLeft as string | null) ?? null
  );
  const currentMarginRightPt = parsePt(
    (activeParent?.attrs.marginRight as string | null) ?? null
  );
  const currentTextIndentPt = parsePt(
    (activeParent?.attrs.textIndent as string | null) ?? null
  );
  const tabStops = (activeParent?.attrs.tabStops as TabStopDef[] | null) ?? [];

  const leftIndentPx = paraBaseLeftPx + currentMarginLeftPt * PT_TO_PX;
  const firstLinePx = leftIndentPx + currentTextIndentPt * PT_TO_PX;
  const rightIndentPx = paraBaseRightPx - currentMarginRightPt * PT_TO_PX;

  useEffect(() => {
    const handleMove = (e: PointerEvent) => {
      const drag = dragRef.current;
      if (!drag || !editor) return;

      const scale = Math.max(0.5, zoomRef.current / 100);
      const dxPx = (e.clientX - drag.startX) / scale;
      const dyPx = e.clientY - drag.startY;
      const nodeName = editor.state.selection.$from.parent.type.name;

      // Page-level margins (ONLY triggered in text margin mode, NEVER by table handles)
      if (drag.kind === "margin-left" && drag.origMm !== undefined) {
        const nextMm = Math.max(
          5,
          Math.min(80, Math.round((drag.origMm + dxPx / MM_TO_PX) * 2) / 2)
        );
        onChangeMargins({ ...marginsRef.current, left: nextMm });
        setDragTooltip(`Lề trái trang (tất cả): ${(nextMm / 10).toFixed(2)} cm`);
        return;
      }
      if (drag.kind === "margin-right" && drag.origMm !== undefined) {
        const nextMm = Math.max(
          5,
          Math.min(80, Math.round((drag.origMm - dxPx / MM_TO_PX) * 2) / 2)
        );
        onChangeMargins({ ...marginsRef.current, right: nextMm });
        setDragTooltip(`Lề phải trang (tất cả): ${(nextMm / 10).toFixed(2)} cm`);
        return;
      }

      // Independent Table Mode handles — NEVER call onChangeMargins!
      if (drag.kind === "table-left" && drag.tablePos !== undefined) {
        const tableNode = editor.state.doc.nodeAt(drag.tablePos);
        if (!tableNode || tableNode.type.name !== "table") return;
        const origIndent = drag.origTableIndentPx ?? 0;
        const nextIndent = Math.max(-160, Math.min(360, Math.round(origIndent + dxPx)));

        if (drag.shiftKey && drag.origColWidths && drag.origColWidths.length > 0) {
          // Shift+drag moves left edge AND resizes column 1
          const delta = nextIndent - origIndent;
          const nextCol0W = Math.max(36, Math.round(drag.origColWidths[0] - delta));
          const tr = editor.state.tr;
          tr.setNodeMarkup(drag.tablePos, undefined, {
            ...tableNode.attrs,
            tableIndentPx: nextIndent,
            tableAlign: "left",
            tableWidthPx: null,
          });
          let rowOffset = drag.tablePos + 1;
          for (let r = 0; r < tableNode.childCount; r++) {
            const rowNode = tableNode.child(r);
            let cellOffset = rowOffset + 1;
            let colCursor = 0;
            for (let c = 0; c < rowNode.childCount; c++) {
              const cellNode = rowNode.child(c);
              const span = Number(cellNode.attrs.colspan ?? 1) || 1;
              if (colCursor === 0 && span === 1) {
                tr.setNodeMarkup(cellOffset, undefined, {
                  ...cellNode.attrs,
                  colwidth: [nextCol0W],
                });
              }
              colCursor += span;
              cellOffset += cellNode.nodeSize;
            }
            rowOffset += rowNode.nodeSize;
          }
          editor.view.dispatch(tr);
          setDragTooltip(
            `Cột 1: ${nextCol0W} px · tblInd: ${(nextIndent / CM_TO_PX).toFixed(2)} cm`
          );
        } else {
          // Default drag translates the ENTIRE table horizontally without changing margins or other tables
          editor.view.dispatch(
            editor.state.tr.setNodeMarkup(drag.tablePos, undefined, {
              ...tableNode.attrs,
              tableIndentPx: nextIndent,
              tableAlign: "left",
            })
          );
          setDragTooltip(`Dịch bảng (tblInd): ${(nextIndent / CM_TO_PX).toFixed(2)} cm`);
        }
        return;
      }

      if (
        drag.kind === "table-col" &&
        drag.tablePos !== undefined &&
        drag.colIndex !== undefined &&
        drag.origColWidths
      ) {
        const tableNode = editor.state.doc.nodeAt(drag.tablePos);
        if (!tableNode || tableNode.type.name !== "table") return;
        const idx = drag.colIndex;
        const origW = drag.origColWidths[idx] ?? 120;
        const nextW = Math.max(36, Math.min(680, Math.round(origW + dxPx)));
        const nextWidths = [...drag.origColWidths];
        nextWidths[idx] = nextW;
        if (idx + 1 < nextWidths.length) {
          nextWidths[idx + 1] = Math.max(
            36,
            Math.round(drag.origColWidths[idx + 1] - (nextW - origW))
          );
        }

        const tr = editor.state.tr;
        let rowOffset = drag.tablePos + 1;
        for (let r = 0; r < tableNode.childCount; r++) {
          const rowNode = tableNode.child(r);
          let cellOffset = rowOffset + 1;
          let colCursor = 0;
          for (let c = 0; c < rowNode.childCount; c++) {
            const cellNode = rowNode.child(c);
            const span = Number(cellNode.attrs.colspan ?? 1) || 1;
            if (span === 1 && colCursor < nextWidths.length) {
              tr.setNodeMarkup(cellOffset, undefined, {
                ...cellNode.attrs,
                colwidth: [nextWidths[colCursor]],
              });
            }
            colCursor += span;
            cellOffset += cellNode.nodeSize;
          }
          rowOffset += rowNode.nodeSize;
        }
        editor.view.dispatch(tr);
        setDragTooltip(`Cột ${idx + 1}: ${nextW} px`);
        return;
      }

      if (
        drag.kind === "table-right" &&
        drag.tablePos !== undefined &&
        drag.origColWidths &&
        drag.origColWidths.length > 0
      ) {
        const tableNode = editor.state.doc.nodeAt(drag.tablePos);
        if (!tableNode || tableNode.type.name !== "table") return;
        const lastIdx = drag.origColWidths.length - 1;
        const origLastW = drag.origColWidths[lastIdx];
        const nextLastW = Math.max(36, Math.min(680, Math.round(origLastW + dxPx)));
        const nextWidths = [...drag.origColWidths];
        nextWidths[lastIdx] = nextLastW;
        const totalW = nextWidths.reduce((s, w) => s + w, 0);

        const tr = editor.state.tr;
        tr.setNodeMarkup(drag.tablePos, undefined, {
          ...tableNode.attrs,
          tableWidthPx: totalW,
        });
        let rowOffset = drag.tablePos + 1;
        for (let r = 0; r < tableNode.childCount; r++) {
          const rowNode = tableNode.child(r);
          let cellOffset = rowOffset + 1;
          let colCursor = 0;
          for (let c = 0; c < rowNode.childCount; c++) {
            const cellNode = rowNode.child(c);
            const span = Number(cellNode.attrs.colspan ?? 1) || 1;
            if (span === 1 && colCursor < nextWidths.length) {
              tr.setNodeMarkup(cellOffset, undefined, {
                ...cellNode.attrs,
                colwidth: [nextWidths[colCursor]],
              });
            }
            colCursor += span;
            cellOffset += cellNode.nodeSize;
          }
          rowOffset += rowNode.nodeSize;
        }
        editor.view.dispatch(tr);
        setDragTooltip(`Rộng bảng: ${(totalW / CM_TO_PX).toFixed(2)} cm`);
        return;
      }

      // Paragraph indent & Tab stops
      if (drag.kind === "first-line" && drag.origPt !== undefined) {
        const nextPt = Math.max(
          -72,
          Math.min(140, Math.round(drag.origPt + dxPx / PT_TO_PX))
        );
        editor.commands.updateAttributes(nodeName, {
          textIndent: Math.abs(nextPt) < 2 ? null : `${nextPt}pt`,
        });
        setDragTooltip(`Dòng đầu: ${((nextPt * 2.54) / 72).toFixed(2)} cm`);
      } else if (drag.kind === "hanging" && drag.origLeftPt !== undefined) {
        const nextLeftPt = Math.max(
          0,
          Math.min(180, Math.round(drag.origLeftPt + dxPx / PT_TO_PX))
        );
        const delta = nextLeftPt - drag.origLeftPt;
        const nextIndent = (drag.origPt ?? 0) - delta;
        editor.commands.updateAttributes(nodeName, {
          marginLeft: nextLeftPt < 2 ? null : `${nextLeftPt}pt`,
          textIndent: Math.abs(nextIndent) < 2 ? null : `${nextIndent}pt`,
        });
        setDragTooltip(`Thụt treo: ${((nextLeftPt * 2.54) / 72).toFixed(2)} cm`);
      } else if (drag.kind === "left-block" && drag.origLeftPt !== undefined) {
        const nextLeftPt = Math.max(
          0,
          Math.min(180, Math.round(drag.origLeftPt + dxPx / PT_TO_PX))
        );
        editor.commands.updateAttributes(nodeName, {
          marginLeft: nextLeftPt < 2 ? null : `${nextLeftPt}pt`,
        });
        setDragTooltip(`Lề trái đoạn: ${((nextLeftPt * 2.54) / 72).toFixed(2)} cm`);
      } else if (drag.kind === "right-indent" && drag.origPt !== undefined) {
        const nextRightPt = Math.max(
          0,
          Math.min(180, Math.round(drag.origPt - dxPx / PT_TO_PX))
        );
        editor.commands.updateAttributes(nodeName, {
          marginRight: nextRightPt < 2 ? null : `${nextRightPt}pt`,
        });
        setDragTooltip(`Lề phải đoạn: ${((nextRightPt * 2.54) / 72).toFixed(2)} cm`);
      } else if (
        drag.kind === "tab-stop" &&
        drag.tabIndex !== undefined &&
        drag.origTabCm !== undefined
      ) {
        const currentStops = [
          ...((editor.state.selection.$from.parent.attrs.tabStops as TabStopDef[] | null) ?? []),
        ];
        if (!currentStops[drag.tabIndex]) return;

        if (dyPx > 28) {
          setDragTooltip("Thả chuột để xóa Tab Stop");
          return;
        }
        const maxCm = Math.max(
          2,
          (paperMmRef.current.width -
            marginsRef.current.left -
            marginsRef.current.right) /
            10
        );
        const nextCm = Math.max(
          0.3,
          Math.min(
            maxCm,
            Math.round((drag.origTabCm + dxPx / (10 * MM_TO_PX)) * 20) / 20
          )
        );
        currentStops[drag.tabIndex] = {
          ...currentStops[drag.tabIndex],
          posCm: nextCm,
        };
        editor.commands.setTabStops(currentStops);
        setDragTooltip(`Tab Stop: ${nextCm.toFixed(2)} cm`);
      }
    };

    const handleUp = (e: PointerEvent) => {
      const drag = dragRef.current;
      if (!drag) return;
      if (
        drag.kind === "tab-stop" &&
        drag.tabIndex !== undefined &&
        e.clientY - drag.startY > 28 &&
        editor
      ) {
        const stops = [
          ...((editor.state.selection.$from.parent.attrs.tabStops as TabStopDef[] | null) ?? []),
        ];
        stops.splice(drag.tabIndex, 1);
        editor.commands.setTabStops(stops);
      }
      dragRef.current = null;
      setDragTooltip(null);
    };

    window.addEventListener("pointermove", handleMove);
    window.addEventListener("pointerup", handleUp);
    return () => {
      window.removeEventListener("pointermove", handleMove);
      window.removeEventListener("pointerup", handleUp);
    };
  }, [editor, onChangeMargins]);

  const handleTrackClick = (e: React.MouseEvent<HTMLDivElement>) => {
    if (!editor || !rulerRef.current) return;
    const rect = rulerRef.current.getBoundingClientRect();
    const scale = Math.max(0.5, zoomPercent / 100);
    const localX = (e.clientX - rect.left) / scale;
    if (localX <= paraBaseLeftPx + 4 || localX >= paraBaseRightPx - 4) return;
    const cmFromLeftBase =
      Math.round(((localX - paraBaseLeftPx) / (10 * MM_TO_PX)) * 20) / 20;
    const nextStops = [
      ...tabStops,
      { posCm: cmFromLeftBase, align: nextTabAlign, leader: "none" as const },
    ];
    editor.commands.setTabStops(nextStops);
  };

  const cmCount = Math.floor(paperMm.width / 10);
  const cmTicks = Array.from({ length: cmCount }, (_, i) => i + 1);

  return (
    <div className="no-print sticky top-0 z-10 bg-workspace-bg/95 backdrop-blur-sm border-b border-slate-200/80 pt-1.5 pb-1.5 px-4 sm:px-6 overflow-x-auto">
      <div
        className="mx-auto flex items-center justify-center gap-1.5"
        style={{
          width: `${Math.round(paperPx.width * (zoomPercent / 100)) + 28}px`,
          minWidth: "fit-content",
        }}
      >
        {/* Tab Stop Align Type Cycler Corner Box */}
        <button
          type="button"
          onClick={() =>
            setNextTabAlign((prev) =>
              prev === "left" ? "center" : prev === "center" ? "right" : "left"
            )
          }
          onDoubleClick={onOpenTabsModal}
          title={`Kiểu Tab tiếp theo: ${
            nextTabAlign === "left"
              ? "Trái (L)"
              : nextTabAlign === "center"
                ? "Giữa (⊥)"
                : "Phải (┘)"
          } · Nhấn đúp mở hộp thoại Tab Stops`}
          className="w-5 h-6 shrink-0 rounded-[2px] border border-slate-300 bg-white text-[10px] font-bold text-slate-700 hover:bg-blue-50 hover:text-workspace-primary flex items-center justify-center"
        >
          {nextTabAlign === "left" ? "L" : nextTabAlign === "center" ? "⊥" : "┘"}
        </button>

        {/* Main Horizontal Ruler Track */}
        <div
          ref={rulerRef}
          onClick={handleTrackClick}
          onDoubleClick={(e) => {
            const rect = rulerRef.current?.getBoundingClientRect();
            if (!rect) return;
            const scale = Math.max(0.5, zoomPercent / 100);
            const lx = (e.clientX - rect.left) / scale;
            if (lx < leftMarginPx || lx > printableRightPx) {
              onOpenPageSetup();
            } else {
              onOpenTabsModal();
            }
          }}
          style={{ width: `${paperPx.width}px`, zoom: zoomPercent / 100 }}
          className="relative h-6 bg-white border border-slate-300 rounded-[2px] shadow-sm select-none shrink-0"
        >
          {/* Shaded page margin areas */}
          <div
            style={{ width: `${leftMarginPx}px` }}
            title="Lề trái trang (tất cả) · Nhấn đúp mở Thiết lập trang"
            className="absolute inset-y-0 left-0 bg-slate-200/85 border-r border-slate-400"
          />
          <div
            style={{ width: `${rightMarginPx}px` }}
            title="Lề phải trang (tất cả) · Nhấn đúp mở Thiết lập trang"
            className="absolute inset-y-0 right-0 bg-slate-200/85 border-l border-slate-400"
          />

          {/* Centimeter ticks */}
          {cmTicks.map((cm) => {
            const x = cm * 10 * MM_TO_PX;
            const halfX = (cm * 10 - 5) * MM_TO_PX;
            return (
              <div key={cm} className="pointer-events-none">
                <div
                  style={{ left: `${halfX}px` }}
                  className="absolute bottom-0 w-px h-1.5 bg-slate-400/70"
                />
                <div
                  style={{ left: `${x}px` }}
                  className="absolute top-0 bottom-0 -translate-x-1/2 flex flex-col items-center justify-between py-0.5"
                >
                  <span className="text-[9px] font-medium text-slate-600 leading-none tabular-nums">
                    {cm}
                  </span>
                  <span className="w-px h-1.5 bg-slate-500" />
                </div>
              </div>
            );
          })}

          {/* Page Margin boundary drags (lower z-index when cursor is inside a table so table handles win) */}
          <div
            role="separator"
            title="Lề trái trang (tất cả)"
            onClick={(e) => e.stopPropagation()}
            onPointerDown={(e) => {
              e.preventDefault();
              e.stopPropagation();
              dragRef.current = {
                kind: "margin-left",
                startX: e.clientX,
                startY: e.clientY,
                origMm: margins.left,
              };
            }}
            style={{ left: `${leftMarginPx - 4}px` }}
            className={`absolute inset-y-0 w-2 cursor-ew-resize hover:bg-blue-400/30 ${
              isInTable ? "z-10" : "z-20"
            }`}
          />
          <div
            role="separator"
            title="Lề phải trang (tất cả)"
            onClick={(e) => e.stopPropagation()}
            onPointerDown={(e) => {
              e.preventDefault();
              e.stopPropagation();
              dragRef.current = {
                kind: "margin-right",
                startX: e.clientX,
                startY: e.clientY,
                origMm: margins.right,
              };
            }}
            style={{ left: `${printableRightPx - 4}px` }}
            className={`absolute inset-y-0 w-2 cursor-ew-resize hover:bg-blue-400/30 ${
              isInTable ? "z-10" : "z-20"
            }`}
          />

          {/* Tab Stop markers */}
          {tabStops.map((stop, idx) => {
            const x = paraBaseLeftPx + stop.posCm * 10 * MM_TO_PX;
            return (
              <button
                key={`${stop.posCm}-${idx}`}
                type="button"
                title={`Tab Stop ${stop.posCm.toFixed(2)} cm (${stop.align}) · Kéo xuống để xóa`}
                onClick={(e) => e.stopPropagation()}
                onDoubleClick={(e) => {
                  e.stopPropagation();
                  onOpenTabsModal();
                }}
                onPointerDown={(e) => {
                  e.preventDefault();
                  e.stopPropagation();
                  dragRef.current = {
                    kind: "tab-stop",
                    startX: e.clientX,
                    startY: e.clientY,
                    tabIndex: idx,
                    origTabCm: stop.posCm,
                  };
                }}
                style={{
                  left: `${Math.max(4, Math.min(paperPx.width - 10, x - 4))}px`,
                }}
                className="absolute bottom-0 w-3 h-3.5 z-30 text-[10px] font-bold leading-none text-workspace-ink hover:text-workspace-primary cursor-ew-resize flex items-end justify-center"
              >
                {stop.align === "left" ? "L" : stop.align === "center" ? "⊥" : "┘"}
              </button>
            );
          })}

          {/* 1. First-line indent (top triangle ▼) */}
          <button
            type="button"
            title={
              isInTable
                ? "Thụt dòng đầu (trong ô đang chọn)"
                : "Thụt dòng đầu (First-line indent)"
            }
            onClick={(e) => e.stopPropagation()}
            onPointerDown={(e) => {
              e.preventDefault();
              e.stopPropagation();
              dragRef.current = {
                kind: "first-line",
                startX: e.clientX,
                startY: e.clientY,
                origPt: currentTextIndentPt,
              };
            }}
            style={{
              left: `${Math.max(0, Math.min(paperPx.width - 10, firstLinePx - 5))}px`,
            }}
            className="absolute top-0 w-2.5 h-2.5 z-30 cursor-ew-resize flex items-start justify-center group"
          >
            <span className="w-0 h-0 border-l-[5px] border-l-transparent border-r-[5px] border-r-transparent border-t-[6px] border-t-workspace-primary group-hover:border-t-blue-800" />
          </button>

          {/* 2. Hanging indent (bottom triangle ▲) */}
          <button
            type="button"
            title={
              isInTable
                ? "Thụt treo (trong ô đang chọn)"
                : "Thụt treo (Hanging indent)"
            }
            onClick={(e) => e.stopPropagation()}
            onPointerDown={(e) => {
              e.preventDefault();
              e.stopPropagation();
              dragRef.current = {
                kind: "hanging",
                startX: e.clientX,
                startY: e.clientY,
                origLeftPt: currentMarginLeftPt,
                origPt: currentTextIndentPt,
              };
            }}
            style={{
              left: `${Math.max(0, Math.min(paperPx.width - 10, leftIndentPx - 5))}px`,
            }}
            className="absolute bottom-[5px] w-2.5 h-2 z-30 cursor-ew-resize flex items-end justify-center group"
          >
            <span className="w-0 h-0 border-l-[5px] border-l-transparent border-r-[5px] border-r-transparent border-b-[5px] border-b-slate-600 group-hover:border-b-workspace-primary" />
          </button>

          {/* 3. Left indent block (bottom square ▪) */}
          <button
            type="button"
            title={
              isInTable
                ? "Lề trái đoạn (trong ô đang chọn)"
                : "Lề trái cả khối đoạn văn (Left indent)"
            }
            onClick={(e) => e.stopPropagation()}
            onPointerDown={(e) => {
              e.preventDefault();
              e.stopPropagation();
              dragRef.current = {
                kind: "left-block",
                startX: e.clientX,
                startY: e.clientY,
                origLeftPt: currentMarginLeftPt,
              };
            }}
            style={{
              left: `${Math.max(0, Math.min(paperPx.width - 8, leftIndentPx - 4))}px`,
            }}
            className="absolute bottom-0 w-2 h-1.5 z-30 bg-slate-600 hover:bg-workspace-primary cursor-ew-resize rounded-[1px]"
          />

          {/* 4. Right indent (right triangle ▲) */}
          <button
            type="button"
            title={
              isInTable
                ? "Thụt lề phải (trong ô đang chọn)"
                : "Thụt lề phải đoạn văn (Right indent)"
            }
            onClick={(e) => e.stopPropagation()}
            onPointerDown={(e) => {
              e.preventDefault();
              e.stopPropagation();
              dragRef.current = {
                kind: "right-indent",
                startX: e.clientX,
                startY: e.clientY,
                origPt: currentMarginRightPt,
              };
            }}
            style={{
              left: `${Math.max(0, Math.min(paperPx.width - 10, rightIndentPx - 5))}px`,
            }}
            className="absolute bottom-0 w-2.5 h-2.5 z-30 cursor-ew-resize flex items-end justify-center group"
          >
            <span className="w-0 h-0 border-l-[5px] border-l-transparent border-r-[5px] border-r-transparent border-b-[6px] border-b-slate-500 group-hover:border-b-workspace-primary" />
          </button>

          {/* Distinct MS Word-style TABLE MODE handles (z-40, never modify pageSetup.margins!) */}
          {activeTable && (
            <>
              {/* Table Left Edge (Move Table / tblInd; hold Shift to resize col 1) */}
              <button
                type="button"
                title="Dịch vị trí bảng (tblInd) · Giữ Shift để đổi rộng cột 1"
                onClick={(e) => e.stopPropagation()}
                onPointerDown={(e) => {
                  e.preventDefault();
                  e.stopPropagation();
                  dragRef.current = {
                    kind: "table-left",
                    startX: e.clientX,
                    startY: e.clientY,
                    shiftKey: e.shiftKey,
                    tablePos: activeTable.tablePos,
                    origTableIndentPx: activeTable.tableIndentPx,
                    origColWidths: activeTable.colGuides.map((g) => g.widthPx),
                  };
                }}
                style={{
                  left: `${Math.max(0, Math.min(paperPx.width - 10, activeTable.tableLeftPx - 5))}px`,
                }}
                className="absolute top-0 bottom-0 w-2.5 z-40 cursor-ew-resize flex items-center justify-center group"
              >
                <span className="w-2.5 h-3.5 rounded-[1px] bg-indigo-50 border border-indigo-600 shadow-sm group-hover:bg-indigo-600 transition-colors" />
              </button>

              {/* Internal Column Dividers */}
              {activeTable.colGuides.slice(0, -1).map((guide, i) => (
                <button
                  key={guide.colIndex}
                  type="button"
                  title={`Đổi rộng cột ${i + 1}–${i + 2}`}
                  onClick={(e) => e.stopPropagation()}
                  onPointerDown={(e) => {
                    e.preventDefault();
                    e.stopPropagation();
                    dragRef.current = {
                      kind: "table-col",
                      startX: e.clientX,
                      startY: e.clientY,
                      colIndex: guide.colIndex,
                      tablePos: activeTable.tablePos,
                      origColWidths: activeTable.colGuides.map((g) => g.widthPx),
                    };
                  }}
                  style={{
                    left: `${Math.max(0, Math.min(paperPx.width - 10, guide.rightPx - 5))}px`,
                  }}
                  className="absolute top-0 bottom-0 w-2.5 z-40 cursor-col-resize flex items-center justify-center group"
                >
                  <span className="w-2 h-3.5 rounded-[1px] bg-white border border-indigo-500 shadow-sm group-hover:bg-indigo-600 transition-colors" />
                </button>
              ))}

              {/* Table Right Edge (resizes last column & tableWidthPx) */}
              <button
                type="button"
                title="Đổi rộng biên phải bảng"
                onClick={(e) => e.stopPropagation()}
                onPointerDown={(e) => {
                  e.preventDefault();
                  e.stopPropagation();
                  dragRef.current = {
                    kind: "table-right",
                    startX: e.clientX,
                    startY: e.clientY,
                    tablePos: activeTable.tablePos,
                    origColWidths: activeTable.colGuides.map((g) => g.widthPx),
                    origTableWidthPx: Math.round(
                      activeTable.tableRightPx - activeTable.tableLeftPx
                    ),
                  };
                }}
                style={{
                  left: `${Math.max(0, Math.min(paperPx.width - 10, activeTable.tableRightPx - 5))}px`,
                }}
                className="absolute top-0 bottom-0 w-2.5 z-40 cursor-ew-resize flex items-center justify-center group"
              >
                <span className="w-2.5 h-3.5 rounded-[1px] bg-indigo-50 border border-indigo-600 shadow-sm group-hover:bg-indigo-600 transition-colors" />
              </button>
            </>
          )}

          {dragTooltip && (
            <span className="absolute -bottom-6 left-1/2 -translate-x-1/2 px-2 py-0.5 rounded bg-slate-900 text-white text-[10px] font-medium tabular-nums whitespace-nowrap pointer-events-none z-50">
              {dragTooltip}
            </span>
          )}
        </div>
      </div>
    </div>
  );
}
