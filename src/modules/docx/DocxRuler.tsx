import { useEffect, useRef, useState } from "react";
import type { Editor } from "@tiptap/react";
import {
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
  tablePos: number;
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
    | "table-col";
  startX: number;
  startY: number;
  origMm?: number;
  origPt?: number;
  origLeftPt?: number;
  tabIndex?: number;
  origTabCm?: number;
  colIndex?: number;
  tablePos?: number;
  origColWidths?: number[];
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

function readActiveTableGuides(
  editor: Editor | null,
  leftMarginPx: number
): TableColGuide[] {
  if (!editor || !editor.isActive("table")) return [];
  try {
    const { $from } = editor.state.selection;
    let tablePos: number | null = null;
    for (let d = $from.depth; d > 0; d--) {
      if ($from.node(d).type.name === "table") {
        tablePos = $from.before(d);
        break;
      }
    }
    if (tablePos === null) return [];

    const domNode = editor.view.nodeDOM(tablePos);
    const tableEl =
      domNode instanceof HTMLTableElement
        ? domNode
        : domNode instanceof HTMLElement
          ? domNode.querySelector("table")
          : null;
    const firstRow = tableEl?.querySelector("tr");
    if (!tableEl || !firstRow) return [];

    const cells = Array.from(firstRow.children).filter(
      (el): el is HTMLElement => el.tagName === "TD" || el.tagName === "TH"
    );
    const tableRect = tableEl.getBoundingClientRect();
    const zoomScale =
      tableEl.offsetWidth > 0 ? tableRect.width / tableEl.offsetWidth : 1;

    let cursor = leftMarginPx;
    return cells.map((cell, idx) => {
      const measuredW =
        zoomScale > 0
          ? cell.getBoundingClientRect().width / zoomScale
          : cell.offsetWidth;
      const widthPx = Math.max(24, measuredW);
      const rightPx = cursor + widthPx;
      const guide = { colIndex: idx, widthPx, rightPx, tablePos: tablePos! };
      cursor = rightPx;
      return guide;
    });
  } catch {
    return [];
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

  const paperMm = getPaperDimensionsMm(config.paperSize, config.orientation);
  const paperPx = getPaperDimensionsPx(config.paperSize, config.orientation);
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

  const leftIndentPx = leftMarginPx + currentMarginLeftPt * PT_TO_PX;
  const firstLinePx = leftIndentPx + currentTextIndentPt * PT_TO_PX;
  const rightIndentPx = printableRightPx - currentMarginRightPt * PT_TO_PX;

  const tableGuides = readActiveTableGuides(editor, leftMarginPx);

  useEffect(() => {
    const handleMove = (e: PointerEvent) => {
      const drag = dragRef.current;
      if (!drag || !editor) return;

      const scale = Math.max(0.5, zoomRef.current / 100);
      const dxPx = (e.clientX - drag.startX) / scale;
      const dyPx = e.clientY - drag.startY;
      const nodeName = editor.state.selection.$from.parent.type.name;

      if (drag.kind === "margin-left" && drag.origMm !== undefined) {
        const nextMm = Math.max(
          10,
          Math.min(55, Math.round(drag.origMm + dxPx / MM_TO_PX))
        );
        onChangeMargins({ ...marginsRef.current, left: nextMm });
        setDragTooltip(`Lề trái: ${(nextMm / 10).toFixed(1)} cm`);
      } else if (drag.kind === "margin-right" && drag.origMm !== undefined) {
        const nextMm = Math.max(
          10,
          Math.min(55, Math.round(drag.origMm - dxPx / MM_TO_PX))
        );
        onChangeMargins({ ...marginsRef.current, right: nextMm });
        setDragTooltip(`Lề phải: ${(nextMm / 10).toFixed(1)} cm`);
      } else if (drag.kind === "first-line" && drag.origPt !== undefined) {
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
      } else if (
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
    if (localX <= leftMarginPx + 4 || localX >= printableRightPx - 4) return;
    const cmFromLeftMargin =
      Math.round(((localX - leftMarginPx) / (10 * MM_TO_PX)) * 20) / 20;
    const nextStops = [...tabStops, { posCm: cmFromLeftMargin, align: nextTabAlign, leader: "none" as const }];
    editor.commands.setTabStops(nextStops);
  };

  const cmCount = Math.floor(paperMm.width / 10);
  const cmTicks = Array.from({ length: cmCount }, (_, i) => i + 1);

  return (
    <div className="no-print sticky top-0 z-10 bg-workspace-bg/95 backdrop-blur-sm border-b border-slate-200/80 pt-1.5 pb-1.5 px-4 sm:px-6 overflow-x-auto">
      <div className="mx-auto flex items-center justify-center gap-1.5" style={{ width: `${Math.round(paperPx.width * (zoomPercent / 100)) + 28}px`, minWidth: "fit-content" }}>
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
          {/* Shaded margin areas */}
          <div
            style={{ width: `${leftMarginPx}px` }}
            title="Nhấn đúp để mở Thiết lập trang"
            className="absolute inset-y-0 left-0 bg-slate-200/85 border-r border-slate-400"
          />
          <div
            style={{ width: `${rightMarginPx}px` }}
            title="Nhấn đúp để mở Thiết lập trang"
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

          {/* Margin boundary drags */}
          <div
            role="separator"
            title="Kéo để chỉnh lề trái"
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
            className="absolute inset-y-0 w-2 cursor-ew-resize z-20 hover:bg-blue-400/30"
          />
          <div
            role="separator"
            title="Kéo để chỉnh lề phải"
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
            className="absolute inset-y-0 w-2 cursor-ew-resize z-20 hover:bg-blue-400/30"
          />

          {/* Tab Stop markers */}
          {tabStops.map((stop, idx) => {
            const x = leftMarginPx + stop.posCm * 10 * MM_TO_PX;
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
                style={{ left: `${Math.max(4, Math.min(paperPx.width - 10, x - 4))}px` }}
                className="absolute bottom-0 w-3 h-3.5 z-30 text-[10px] font-bold leading-none text-workspace-ink hover:text-workspace-primary cursor-ew-resize flex items-end justify-center"
              >
                {stop.align === "left" ? "L" : stop.align === "center" ? "⊥" : "┘"}
              </button>
            );
          })}

          {/* 1. First-line indent (top triangle ▼) */}
          <button
            type="button"
            title="Thụt dòng đầu (First-line indent)"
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
            style={{ left: `${Math.max(0, Math.min(paperPx.width - 10, firstLinePx - 5))}px` }}
            className="absolute top-0 w-2.5 h-2.5 z-30 cursor-ew-resize flex items-start justify-center group"
          >
            <span className="w-0 h-0 border-l-[5px] border-l-transparent border-r-[5px] border-r-transparent border-t-[6px] border-t-workspace-primary group-hover:border-t-blue-800" />
          </button>

          {/* 2. Hanging indent (bottom triangle ▲) */}
          <button
            type="button"
            title="Thụt treo (Hanging indent)"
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
            style={{ left: `${Math.max(0, Math.min(paperPx.width - 10, leftIndentPx - 5))}px` }}
            className="absolute bottom-[5px] w-2.5 h-2 z-30 cursor-ew-resize flex items-end justify-center group"
          >
            <span className="w-0 h-0 border-l-[5px] border-l-transparent border-r-[5px] border-r-transparent border-b-[5px] border-b-slate-600 group-hover:border-b-workspace-primary" />
          </button>

          {/* 3. Left indent block (bottom square ▪) */}
          <button
            type="button"
            title="Lề trái cả khối đoạn văn (Left indent)"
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
            style={{ left: `${Math.max(0, Math.min(paperPx.width - 8, leftIndentPx - 4))}px` }}
            className="absolute bottom-0 w-2 h-1.5 z-30 bg-slate-600 hover:bg-workspace-primary cursor-ew-resize rounded-[1px]"
          />

          {/* 4. Right indent (right triangle ▲) */}
          <button
            type="button"
            title="Thụt lề phải đoạn văn (Right indent)"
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
            style={{ left: `${Math.max(0, Math.min(paperPx.width - 10, rightIndentPx - 5))}px` }}
            className="absolute bottom-0 w-2.5 h-2.5 z-30 cursor-ew-resize flex items-end justify-center group"
          >
            <span className="w-0 h-0 border-l-[5px] border-l-transparent border-r-[5px] border-r-transparent border-b-[6px] border-b-slate-500 group-hover:border-b-workspace-primary" />
          </button>

          {/* Table Column Dividers */}
          {tableGuides.map((guide, i) => (
            <button
              key={guide.colIndex}
              type="button"
              title={`Kéo chỉnh độ rộng cột ${i + 1}`}
              onClick={(e) => e.stopPropagation()}
              onPointerDown={(e) => {
                e.preventDefault();
                e.stopPropagation();
                dragRef.current = {
                  kind: "table-col",
                  startX: e.clientX,
                  startY: e.clientY,
                  colIndex: guide.colIndex,
                  tablePos: guide.tablePos,
                  origColWidths: tableGuides.map((g) => Math.round(g.widthPx)),
                };
              }}
              style={{ left: `${Math.max(0, Math.min(paperPx.width - 8, guide.rightPx - 4))}px` }}
              className="absolute inset-y-0 w-2 z-20 cursor-col-resize flex items-center justify-center group"
            >
              <span className="w-[3px] h-4 rounded-full bg-blue-500/75 group-hover:bg-blue-700 group-hover:h-full transition-all" />
            </button>
          ))}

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
