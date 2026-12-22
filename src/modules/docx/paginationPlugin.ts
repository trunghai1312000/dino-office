import { Extension } from "@tiptap/core";
import { Plugin, PluginKey } from "@tiptap/pm/state";
import { Decoration, DecorationSet } from "@tiptap/pm/view";
import {
  MM_TO_PX,
  getPaperDimensionsPx,
  type DocxDocumentConfig,
  type DocxViewMode,
} from "@/modules/docx/types";

export const paginationPluginKey = new PluginKey<DecorationSet>("vnDocxPagination");

export interface PaginationStats {
  pageCount: number;
  cursorPage: number;
}

interface PaginationBreak {
  pos: number;
  fillerPx: number;
  prevPageNumber: number;
  nextPageNumber: number;
  totalPages: number;
}

function formatPageNumLabel(
  pageNumber: number,
  totalPages: number,
  format: DocxDocumentConfig["pageNumberFormat"]
): string {
  return format === "page-of-total"
    ? `Trang ${pageNumber} / ${totalPages}`
    : `${pageNumber}`;
}

function buildPageBreakWidget(
  br: PaginationBreak,
  config: DocxDocumentConfig
): HTMLElement {
  const wrap = document.createElement("div");
  wrap.className = "vn-page-gap-widget no-print";
  wrap.setAttribute("contenteditable", "false");
  wrap.setAttribute("data-page-break-widget", "true");

  const leftPx = Math.round(config.margins.left * MM_TO_PX);
  const rightPx = Math.round(config.margins.right * MM_TO_PX);
  const topPx = Math.round(config.margins.top * MM_TO_PX);
  const bottomPx = Math.round(config.margins.bottom * MM_TO_PX);

  wrap.style.marginLeft = `-${leftPx}px`;
  wrap.style.marginRight = `-${rightPx}px`;

  // 1. Remaining white space + bottom footer on previous page
  const prevFooter = document.createElement("div");
  prevFooter.className = "vn-page-edge-footer";
  prevFooter.setAttribute("data-header-footer", "footer");
  prevFooter.style.height = `${Math.max(0, br.fillerPx) + bottomPx}px`;
  prevFooter.style.paddingLeft = `${leftPx}px`;
  prevFooter.style.paddingRight = `${rightPx}px`;
  prevFooter.style.paddingBottom = `${Math.max(12, Math.round(bottomPx * 0.35))}px`;

  const showPrevFooter = !(config.differentFirstPage && br.prevPageNumber === 1);
  if (showPrevFooter) {
    const showFooterPageNum =
      config.pageNumberEnabled && config.pageNumberPosition === "bottom";
    const row = document.createElement("div");
    row.className = `vn-hf-row vn-hf-align-${config.pageNumberAlign}`;
    if (config.footerText) {
      const span = document.createElement("span");
      span.className = "vn-hf-text";
      span.textContent = config.footerText;
      row.appendChild(span);
    }
    if (showFooterPageNum) {
      const num = document.createElement("span");
      num.className = "vn-hf-num";
      num.textContent = formatPageNumLabel(
        br.prevPageNumber,
        br.totalPages,
        config.pageNumberFormat
      );
      row.appendChild(num);
    }
    prevFooter.appendChild(row);
  }
  wrap.appendChild(prevFooter);

  // 2. Gray page separator strip
  const sep = document.createElement("div");
  sep.className = "vn-page-separator";
  wrap.appendChild(sep);

  // 3. Top header margin area on next page
  const nextHeader = document.createElement("div");
  nextHeader.className = "vn-page-edge-header";
  nextHeader.setAttribute("data-header-footer", "header");
  nextHeader.style.height = `${topPx}px`;
  nextHeader.style.paddingLeft = `${leftPx}px`;
  nextHeader.style.paddingRight = `${rightPx}px`;
  nextHeader.style.paddingTop = `${Math.max(10, Math.round(topPx * 0.3))}px`;

  const showHeaderPageNum =
    config.pageNumberEnabled && config.pageNumberPosition === "top";
  if (config.headerText || showHeaderPageNum) {
    const row = document.createElement("div");
    row.className = `vn-hf-row vn-hf-align-${config.pageNumberAlign}`;
    if (config.headerText) {
      const span = document.createElement("span");
      span.className = "vn-hf-text";
      span.textContent = config.headerText;
      row.appendChild(span);
    }
    if (showHeaderPageNum) {
      const num = document.createElement("span");
      num.className = "vn-hf-num";
      num.textContent = formatPageNumLabel(
        br.nextPageNumber,
        br.totalPages,
        config.pageNumberFormat
      );
      row.appendChild(num);
    }
    nextHeader.appendChild(row);
  }
  wrap.appendChild(nextHeader);

  return wrap;
}

export interface PaginationController {
  getConfig: () => DocxDocumentConfig;
  getViewMode: () => DocxViewMode;
  onStats: (stats: PaginationStats) => void;
}

export function createPaginationExtension(controller: PaginationController) {
  return Extension.create({
    name: "vnDocxPagination",

    addProseMirrorPlugins() {
      let timer: number | null = null;
      let lastSignature = "";
      let lastPageCount = 1;
      let lastCursorPage = 1;
      let breakPositions: Array<{ page: number; pos: number }> = [];

      const computeCursorPage = (selPos: number): number => {
        let page = 1;
        for (const bp of breakPositions) {
          if (selPos >= bp.pos) page = bp.page;
        }
        return page;
      };

      const runLayoutPass = (view: import("@tiptap/pm/view").EditorView) => {
        if (view.isDestroyed) return;
        const config = controller.getConfig();
        const mode = controller.getViewMode();

        if (mode !== "print") {
          breakPositions = [];
          const emptySig = "wide";
          if (emptySig !== lastSignature) {
            lastSignature = emptySig;
            view.dispatch(
              view.state.tr.setMeta(paginationPluginKey, DecorationSet.empty)
            );
          }
          if (lastPageCount !== 1 || lastCursorPage !== 1) {
            lastPageCount = 1;
            lastCursorPage = 1;
            controller.onStats({ pageCount: 1, cursorPage: 1 });
          }
          return;
        }

        const paperPx = getPaperDimensionsPx(
          config.paperSize,
          config.orientation,
          config.customPaperMm
        );
        const topPx = Math.round(config.margins.top * MM_TO_PX);
        const bottomPx = Math.round(config.margins.bottom * MM_TO_PX);
        const maxContentH = Math.max(180, paperPx.height - topPx - bottomPx);

        const rawBreaks: Array<{ pos: number; fillerPx: number; nextPage: number }> = [];
        let pageIdx = 1;
        let usedH = 0;
        let prevMarginBottom = 0;

        view.state.doc.forEach((node, pos) => {
          const dom = view.nodeDOM(pos);
          if (!(dom instanceof HTMLElement)) return;
          if (dom.hasAttribute("data-page-break-widget")) return;

          const style = window.getComputedStyle(dom);
          const marginTop = parseFloat(style.marginTop) || 0;
          const marginBottom = parseFloat(style.marginBottom) || 0;
          const boxH = Math.ceil(dom.offsetHeight);

          if (node.type.name === "pageBreak") {
            const filler = Math.max(0, maxContentH - usedH);
            pageIdx += 1;
            rawBreaks.push({ pos, fillerPx: Math.round(filler), nextPage: pageIdx });
            usedH = 0;
            prevMarginBottom = 0;
            return;
          }

          // Approximate CSS vertical margin collapsing + 4px bottom safety guard
          // so lines near the bottom edge move cleanly to the next page instead of clipping.
          const gap = usedH > 0 ? Math.max(prevMarginBottom, marginTop) : 0;
          const stepH = gap + boxH;

          if (usedH > 0 && usedH + stepH > maxContentH - 4) {
            const filler = Math.max(0, maxContentH - usedH);
            pageIdx += 1;
            rawBreaks.push({ pos, fillerPx: Math.round(filler), nextPage: pageIdx });
            usedH = boxH;
            prevMarginBottom = marginBottom;
          } else {
            usedH += stepH;
            prevMarginBottom = marginBottom;
          }
        });

        const totalPages = pageIdx;
        breakPositions = rawBreaks.map((b) => ({ page: b.nextPage, pos: b.pos }));
        const cursorPage = computeCursorPage(view.state.selection.from);

        const sig = `${totalPages}|${config.paperSize}|${config.orientation}|${config.customPaperMm?.width ?? ""}x${config.customPaperMm?.height ?? ""}|${config.margins.top},${config.margins.bottom},${config.margins.left},${config.margins.right}|${config.headerText}|${config.footerText}|${config.pageNumberEnabled}|${config.pageNumberPosition}|${config.pageNumberAlign}|${config.pageNumberFormat}|${config.differentFirstPage}|${rawBreaks.map((b) => `${b.pos}:${b.fillerPx}`).join(",")}`;

        if (sig !== lastSignature) {
          lastSignature = sig;
          const decos = rawBreaks.map((br) =>
            Decoration.widget(
              br.pos,
              () =>
                buildPageBreakWidget(
                  {
                    pos: br.pos,
                    fillerPx: br.fillerPx,
                    prevPageNumber: br.nextPage - 1,
                    nextPageNumber: br.nextPage,
                    totalPages,
                  },
                  config
                ),
              {
                side: -1,
                ignoreSelection: true,
                key: `pb-${br.nextPage}-${br.pos}`,
              }
            )
          );
          const decoSet = DecorationSet.create(view.state.doc, decos);
          view.dispatch(view.state.tr.setMeta(paginationPluginKey, decoSet));
        }

        if (totalPages !== lastPageCount || cursorPage !== lastCursorPage) {
          lastPageCount = totalPages;
          lastCursorPage = cursorPage;
          controller.onStats({ pageCount: totalPages, cursorPage });
        }
      };

      const schedule = (view: import("@tiptap/pm/view").EditorView) => {
        if (timer !== null) window.clearTimeout(timer);
        timer = window.setTimeout(() => {
          window.requestAnimationFrame(() => runLayoutPass(view));
        }, 120);
      };

      return [
        new Plugin<DecorationSet>({
          key: paginationPluginKey,
          state: {
            init() {
              return DecorationSet.empty;
            },
            apply(tr, old) {
              const meta = tr.getMeta(paginationPluginKey) as
                | DecorationSet
                | undefined;
              if (meta) return meta;
              if (tr.getMeta("vnPaginationRefresh") !== undefined) {
                lastSignature = "";
              }
              return old.map(tr.mapping, tr.doc);
            },
          },
          props: {
            decorations(state) {
              return paginationPluginKey.getState(state);
            },
          },
          view(editorView) {
            const handleImgLoad = (e: Event) => {
              if ((e.target as HTMLElement | null)?.tagName === "IMG") {
                schedule(editorView);
              }
            };
            let prevSigSeen = lastSignature;
            editorView.dom.addEventListener("load", handleImgLoad, true);
            if (typeof document !== "undefined" && document.fonts?.ready) {
              void document.fonts.ready.then(() => schedule(editorView));
            }
            let resizeObserver: ResizeObserver | null = null;
            if (typeof ResizeObserver !== "undefined") {
              resizeObserver = new ResizeObserver(() => schedule(editorView));
              resizeObserver.observe(editorView.dom);
            }
            schedule(editorView);
            return {
              update(view, prevState) {
                if (view.state.doc !== prevState.doc || lastSignature !== prevSigSeen) {
                  prevSigSeen = lastSignature;
                  schedule(view);
                } else if (view.state.selection !== prevState.selection) {
                  const cp = computeCursorPage(view.state.selection.from);
                  if (cp !== lastCursorPage) {
                    lastCursorPage = cp;
                    controller.onStats({ pageCount: lastPageCount, cursorPage: cp });
                  }
                }
              },
              destroy() {
                editorView.dom.removeEventListener("load", handleImgLoad, true);
                resizeObserver?.disconnect();
                if (timer !== null) window.clearTimeout(timer);
              },
            };
          },
        }),
      ];
    },
  });
}
