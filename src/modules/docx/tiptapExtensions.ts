import { Extension, Mark, Node, mergeAttributes } from "@tiptap/core";
import FindAndReplace from "@tiptap/extension-find-and-replace";
import Image from "@tiptap/extension-image";
import InvisibleCharacters, {
  HardBreakNode,
  InvisibleNode,
  ParagraphNode,
  SpaceCharacter,
} from "@tiptap/extension-invisible-characters";
import {
  Table,
  TableCell,
  TableHeader,
  TableRow,
  updateColumns,
} from "@tiptap/extension-table";
import { Plugin, PluginKey } from "@tiptap/pm/state";
import { CellSelection } from "@tiptap/pm/tables";
import type { EditorView, NodeView, ViewMutationRecord } from "@tiptap/pm/view";
import type { Node as PMNode } from "@tiptap/pm/model";
import TableOfContents from "@tiptap/extension-table-of-contents";
import TextAlign from "@tiptap/extension-text-align";
import {
  Color,
  FontFamily,
  TextStyle,
} from "@tiptap/extension-text-style";
import { Placeholder, Selection } from "@tiptap/extensions";
import { ReactNodeViewRenderer } from "@tiptap/react";
import StarterKit from "@tiptap/starter-kit";
import { sanitizeMathml } from "./sanitizeMathml";
import { latexToOmml, ommlToMathML } from "@/engines/docx-engine/math";
import {
  DEFAULT_SHAPE_ATTRS,
  ShapeNodeView,
  type DocxShapeAttrs,
  type DocxShapeType,
} from "@/modules/docx/ShapeNodeView";
import {
  CM_TO_PX,
  type CellBorderPreset,
  type CellSideBorders,
  type TabLeader,
  type TabStopDef,
} from "@/modules/docx/types";

export type TextCaseTransform = "upper" | "lower" | "title" | "sentence";

declare module "@tiptap/core" {
  interface Commands<ReturnType> {
    fontSizeStep: {
      stepFontSize: (deltaPt: number) => ReturnType;
    };
    textHighlight: {
      setHighlight: (color: string) => ReturnType;
      unsetHighlight: () => ReturnType;
    };
    superscriptMark: {
      toggleSuperscript: () => ReturnType;
    };
    subscriptMark: {
      toggleSubscript: () => ReturnType;
    };
    docxLink: {
      setDocxLink: (href: string) => ReturnType;
      unsetDocxLink: () => ReturnType;
    };
    tabChar: {
      insertTabStopChar: (opts?: {
        leader?: TabLeader;
        posCm?: number;
        defaultTabCm?: number;
      }) => ReturnType;
    };
    paragraphFormatting: {
      setLineHeight: (lineHeight: string | null) => ReturnType;
      setParagraphSpacing: (opts: {
        spaceBefore?: string | null;
        spaceAfter?: string | null;
      }) => ReturnType;
      setParagraphShading: (color: string | null) => ReturnType;
      setParagraphBorder: (preset: "none" | "bottom" | "box" | "left") => ReturnType;
      setTabStops: (stops: TabStopDef[]) => ReturnType;
      toggleFirstLineIndent: () => ReturnType;
      increaseIndent: () => ReturnType;
      decreaseIndent: () => ReturnType;
      transformSelectionCase: (mode: TextCaseTransform) => ReturnType;
    };
    pageBreak: {
      insertPageBreak: () => ReturnType;
    };
    docxShape: {
      insertDocxShape: (
        shapeType: DocxShapeType,
        overrides?: Partial<DocxShapeAttrs>
      ) => ReturnType;
    };
    tableExtras: {
      toggleTableBorderless: () => ReturnType;
      setTableProperties: (opts: {
        dataLayout?: string | null;
        tableWidthPct?: number | null;
        tableWidthPx?: number | null;
        tableIndentPx?: number | null;
        tableAlign?: "left" | "center" | "right" | null;
        cellPaddingPx?: number | null;
        cellPadV?: number | null;
        cellPadH?: number | null;
        repeatHeaderRow?: boolean;
        tablePos?: number;
      }) => ReturnType;
      setTableIndent: (indentPx: number, tablePos?: number) => ReturnType;
      selectTableAt: (tablePos: number) => ReturnType;
      equalizeColumnWidths: () => ReturnType;
      setCellVerticalAlign: (align: "top" | "middle" | "bottom") => ReturnType;
      setCellBackground: (color: string | null) => ReturnType;
      applyTableBorderPreset: (
        preset: CellBorderPreset,
        color?: string,
        widthPx?: number
      ) => ReturnType;
    };
    docxEquation: {
      insertDocxEquation: (attrs: {
        latex: string;
        omml: string;
        mathml: string;
        display?: "inline" | "block";
      }) => ReturnType;
      updateDocxEquationAt: (
        pos: number,
        attrs: {
          latex: string;
          omml: string;
          mathml: string;
          display?: "inline" | "block";
        }
      ) => ReturnType;
    };
    docxBookmark: {
      setDocxBookmark: (name: string) => ReturnType;
      unsetDocxBookmark: () => ReturnType;
    };
    docxFootnoteRef: {
      insertDocxNoteRef: (attrs: {
        noteId: string;
        kind: "footnote" | "endnote";
        marker: string;
      }) => ReturnType;
    };
    listStyleAttributes: {
      setBulletListStyle: (style: string) => ReturnType;
      setOrderedListStyle: (style: string, start?: number) => ReturnType;
      setOrderedListStart: (start: number) => ReturnType;
    };
    docxComment: {
      setDocxCommentMark: (commentId: string) => ReturnType;
      unsetDocxCommentMark: (commentId?: string) => ReturnType;
    };
    docxMergeField: {
      insertMergeField: (fieldName: string) => ReturnType;
    };
  }
}

export const FontSize = Extension.create({
  name: "fontSize",

  addOptions() {
    return { types: ["textStyle"] };
  },

  addGlobalAttributes() {
    return [
      {
        types: this.options.types,
        attributes: {
          fontSize: {
            default: null,
            parseHTML: (element) =>
              element.style.fontSize?.replace(/['"]+/g, "") || null,
            renderHTML: (attributes) => {
              if (!attributes.fontSize) return {};
              return { style: `font-size: ${attributes.fontSize}` };
            },
          },
        },
      },
    ];
  },

  addCommands() {
    return {
      setFontSize:
        (fontSize: string) =>
        ({ chain }) =>
          chain().setMark("textStyle", { fontSize }).run(),
      unsetFontSize:
        () =>
        ({ chain }) =>
          chain()
            .setMark("textStyle", { fontSize: null })
            .removeEmptyTextStyle()
            .run(),
      stepFontSize:
        (deltaPt: number) =>
        ({ editor, chain }) => {
          const raw = editor.getAttributes("textStyle").fontSize as
            | string
            | undefined;
          const cur = raw ? parseFloat(raw) : 13;
          const next = Math.max(
            8,
            Math.min(72, Math.round((cur + deltaPt) * 2) / 2)
          );
          return chain().setMark("textStyle", { fontSize: `${next}pt` }).run();
        },
    };
  },

  addKeyboardShortcuts() {
    return {
      "Mod-]": () => this.editor.commands.stepFontSize(1),
      "Mod-[": () => this.editor.commands.stepFontSize(-1),
    };
  },
});

export const TextHighlight = Mark.create({
  name: "textHighlight",

  addAttributes() {
    return {
      color: {
        default: "#FEF08A",
        parseHTML: (element) => element.style.backgroundColor || "#FEF08A",
        renderHTML: (attributes) => {
          if (!attributes.color) return {};
          return { style: `background-color: ${attributes.color}` };
        },
      },
    };
  },

  parseHTML() {
    return [{ tag: "mark" }];
  },

  renderHTML({ HTMLAttributes }) {
    return ["mark", mergeAttributes(HTMLAttributes), 0];
  },

  addCommands() {
    return {
      setHighlight:
        (color: string) =>
        ({ commands }) =>
          commands.setMark(this.name, { color }),
      unsetHighlight:
        () =>
        ({ commands }) =>
          commands.unsetMark(this.name),
    };
  },
});

export const SuperscriptMark = Mark.create({
  name: "superscriptMark",
  excludes: "subscriptMark",
  parseHTML() {
    return [{ tag: "sup" }];
  },
  renderHTML({ HTMLAttributes }) {
    return ["sup", mergeAttributes(HTMLAttributes), 0];
  },
  addCommands() {
    return {
      toggleSuperscript:
        () =>
        ({ commands }) =>
          commands.toggleMark(this.name),
    };
  },
});

export const SubscriptMark = Mark.create({
  name: "subscriptMark",
  excludes: "superscriptMark",
  parseHTML() {
    return [{ tag: "sub" }];
  },
  renderHTML({ HTMLAttributes }) {
    return ["sub", mergeAttributes(HTMLAttributes), 0];
  },
  addCommands() {
    return {
      toggleSubscript:
        () =>
        ({ commands }) =>
          commands.toggleMark(this.name),
    };
  },
});

export const DocxLink = Mark.create({
  name: "docxLink",
  inclusive: false,

  addAttributes() {
    return {
      href: {
        default: null,
        parseHTML: (el) => el.getAttribute("href"),
        renderHTML: (attrs) =>
          attrs.href
            ? {
                href: attrs.href,
                target: "_blank",
                rel: "noopener noreferrer",
              }
            : {},
      },
    };
  },

  parseHTML() {
    return [{ tag: "a[href]" }];
  },

  renderHTML({ HTMLAttributes }) {
    return ["a", mergeAttributes(HTMLAttributes), 0];
  },

  addCommands() {
    return {
      setDocxLink:
        (href: string) =>
        ({ commands }) =>
          commands.setMark(this.name, { href }),
      unsetDocxLink:
        () =>
        ({ commands }) =>
          commands.unsetMark(this.name),
    };
  },
});

export const TabCharNode = Node.create({
  name: "tabChar",
  group: "inline",
  inline: true,
  atom: true,
  selectable: true,

  addAttributes() {
    return {
      leader: {
        default: "none",
        parseHTML: (el) => (el.getAttribute("data-leader") as TabLeader) || "none",
        renderHTML: (attrs) => ({ "data-leader": attrs.leader || "none" }),
      },
      posCm: {
        default: null,
        parseHTML: (el) => {
          const val = el.getAttribute("data-pos-cm");
          return val ? Number(val) : null;
        },
        renderHTML: (attrs) =>
          attrs.posCm ? { "data-pos-cm": String(attrs.posCm) } : {},
      },
      defaultTabCm: {
        default: null,
        parseHTML: (el) => {
          const val = el.getAttribute("data-default-tab-cm");
          return val ? Number(val) : null;
        },
        renderHTML: (attrs) =>
          attrs.defaultTabCm
            ? { "data-default-tab-cm": String(attrs.defaultTabCm) }
            : {},
      },
    };
  },

  parseHTML() {
    return [{ tag: 'span[data-tab-stop="true"]' }];
  },

  renderHTML({ HTMLAttributes }) {
    const leader = (HTMLAttributes["data-leader"] as TabLeader) || "none";
    return [
      "span",
      mergeAttributes(HTMLAttributes, {
        "data-tab-stop": "true",
        class: `vn-tab-stop vn-tab-leader-${leader}`,
        style: "min-width: 0px",
      }),
      "\t",
    ];
  },

  addCommands() {
    return {
      insertTabStopChar:
        (opts) =>
        ({ commands }) =>
          commands.insertContent({
            type: this.name,
            attrs: {
              leader: opts?.leader ?? "none",
              posCm: opts?.posCm ?? null,
              defaultTabCm: opts?.defaultTabCm ?? null,
            },
          }),
    };
  },
});

const tabStopLayoutPluginKey = new PluginKey("vnTabStopLayout");

function layoutParagraphTabStops(rootDom: HTMLElement) {
  const blocks = rootDom.querySelectorAll<HTMLElement>("p, h1, h2, h3, h4");
  for (const block of blocks) {
    const tabs = block.querySelectorAll<HTMLElement>('span[data-tab-stop="true"]');
    if (tabs.length === 0) continue;

    const blockRect = block.getBoundingClientRect();
    const scale =
      block.offsetWidth > 0 ? blockRect.width / block.offsetWidth : 1;
    const safeScale = scale > 0.1 ? scale : 1;

    let explicitStops: TabStopDef[] = [];
    const rawStops = block.getAttribute("data-tab-stops");
    if (rawStops) {
      try {
        const parsed = JSON.parse(rawStops);
        if (Array.isArray(parsed)) {
          explicitStops = [...parsed].sort((a, b) => a.posCm - b.posCm);
        }
      } catch {
        explicitStops = [];
      }
    }

    const firstDefault = Number(tabs[0].getAttribute("data-default-tab-cm"));
    const defaultTabCm =
      Number.isFinite(firstDefault) && firstDefault > 0.2 ? firstDefault : 1.27;
    const defaultTabPx = defaultTabCm * CM_TO_PX;

    // Reset widths briefly before measuring left-to-right sequentially so
    // each tab computes exact remaining distance to its target column stop.
    const prevWidths: string[] = [];
    for (const tab of tabs) {
      prevWidths.push(tab.style.width);
      tab.style.width = "0px";
      tab.style.minWidth = "0px";
    }

    const computedWidths: string[] = [];
    for (const tab of tabs) {
      const relX = Math.max(
        0,
        (tab.getBoundingClientRect().left - blockRect.left) / safeScale
      );
      let targetX: number | null = null;
      for (const stop of explicitStops) {
        const stopPx = stop.posCm * CM_TO_PX;
        if (stopPx > relX + 6) {
          targetX = stopPx;
          break;
        }
      }
      if (targetX === null) {
        targetX = Math.ceil((relX + 6) / defaultTabPx) * defaultTabPx;
      }
      const nextWidthPx = Math.max(12, Math.round(targetX - relX));
      const nextCss = `${nextWidthPx}px`;
      tab.style.width = nextCss;
      computedWidths.push(nextCss);
    }

    // Avoid unnecessary style writes if unchanged
    void prevWidths;
    void computedWidths;
  }
}

export const TabStopLayoutExtension = Extension.create({
  name: "vnTabStopLayout",

  addProseMirrorPlugins() {
    let rafId: number | null = null;
    let resizeObserver: ResizeObserver | null = null;

    const schedule = (view: EditorView) => {
      if (rafId !== null || view.isDestroyed) return;
      rafId = window.requestAnimationFrame(() => {
        rafId = null;
        if (!view.isDestroyed && view.dom) {
          layoutParagraphTabStops(view.dom);
        }
      });
    };

    return [
      new Plugin({
        key: tabStopLayoutPluginKey,
        view(editorView) {
          schedule(editorView);
          if (typeof document !== "undefined" && document.fonts?.ready) {
            void document.fonts.ready.then(() => schedule(editorView));
          }
          if (typeof ResizeObserver !== "undefined") {
            resizeObserver = new ResizeObserver(() => schedule(editorView));
            resizeObserver.observe(editorView.dom);
          }
          return {
            update(view, prevState) {
              if (view.state.doc !== prevState.doc) {
                schedule(view);
              }
            },
            destroy() {
              if (rafId !== null) window.cancelAnimationFrame(rafId);
              resizeObserver?.disconnect();
            },
          };
        },
      }),
    ];
  },
});

function parsePtValue(raw?: string | null): number {
  if (!raw) return 0;
  const m = raw.match(/([\d.]+)/);
  if (!m) return 0;
  const num = Number(m[1]);
  if (!Number.isFinite(num)) return 0;
  return raw.toLowerCase().includes("px") ? num * 0.75 : num;
}

function parseTabStopsAttr(el: HTMLElement): TabStopDef[] | null {
  const raw = el.getAttribute("data-tab-stops");
  if (!raw) return null;
  try {
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : null;
  } catch {
    return null;
  }
}

function applyTextCase(text: string, mode: TextCaseTransform): string {
  switch (mode) {
    case "upper":
      return text.toLocaleUpperCase("vi-VN");
    case "lower":
      return text.toLocaleLowerCase("vi-VN");
    case "title":
      return text
        .toLocaleLowerCase("vi-VN")
        .replace(/(^|[\s([{"'-])(\p{L})/gu, (_, sep, ch) => {
          return `${sep}${ch.toLocaleUpperCase("vi-VN")}`;
        });
    case "sentence": {
      const lower = text.toLocaleLowerCase("vi-VN");
      return lower.replace(
        /(^\s*|([.!?]\s+))(\p{L})/gu,
        (_, prefix, _p2, ch) => `${prefix}${ch.toLocaleUpperCase("vi-VN")}`
      );
    }
  }
}

function buildParagraphStyleAttr(attrs: Record<string, unknown>): string {
  const parts: string[] = [];
  if (typeof attrs.textIndent === "string" && attrs.textIndent) {
    parts.push(`text-indent: ${attrs.textIndent}`);
  }
  if (typeof attrs.marginLeft === "string" && attrs.marginLeft) {
    parts.push(`margin-left: ${attrs.marginLeft}`);
  }
  if (typeof attrs.marginRight === "string" && attrs.marginRight) {
    parts.push(`margin-right: ${attrs.marginRight}`);
  }
  if (typeof attrs.lineHeight === "string" && attrs.lineHeight) {
    parts.push(`line-height: ${attrs.lineHeight}`);
  }
  if (typeof attrs.spaceBefore === "string" && attrs.spaceBefore) {
    parts.push(`margin-top: ${attrs.spaceBefore}`);
  }
  if (typeof attrs.spaceAfter === "string" && attrs.spaceAfter) {
    parts.push(`margin-bottom: ${attrs.spaceAfter}`);
  }
  if (typeof attrs.backgroundColor === "string" && attrs.backgroundColor) {
    parts.push(`background-color: ${attrs.backgroundColor}`);
    parts.push("padding: 3px 6px");
  }
  if (attrs.borderPreset === "bottom") {
    parts.push("border-bottom: 1.5px solid #0f172a");
    parts.push("padding-bottom: 4px");
  } else if (attrs.borderPreset === "box") {
    parts.push("border: 1px solid #64748b");
    parts.push("padding: 6px 8px");
  } else if (attrs.borderPreset === "left") {
    parts.push("border-left: 3px solid #2563eb");
    parts.push("padding-left: 10px");
  }
  return parts.join("; ");
}

export const ParagraphFormatting = Extension.create({
  name: "paragraphFormatting",

  addOptions() {
    return {
      types: ["paragraph", "heading"],
    };
  },

  addGlobalAttributes() {
    return [
      {
        types: this.options.types,
        attributes: {
          textIndent: {
            default: null,
            parseHTML: (el) => el.style.textIndent || null,
            renderHTML: (attrs) =>
              attrs.textIndent ? { style: `text-indent: ${attrs.textIndent}` } : {},
          },
          marginLeft: {
            default: null,
            parseHTML: (el) => el.style.marginLeft || null,
            renderHTML: (attrs) =>
              attrs.marginLeft ? { style: `margin-left: ${attrs.marginLeft}` } : {},
          },
          marginRight: {
            default: null,
            parseHTML: (el) => el.style.marginRight || null,
            renderHTML: (attrs) =>
              attrs.marginRight ? { style: `margin-right: ${attrs.marginRight}` } : {},
          },
          lineHeight: {
            default: null,
            parseHTML: (el) => el.style.lineHeight || null,
            renderHTML: (attrs) =>
              attrs.lineHeight ? { style: `line-height: ${attrs.lineHeight}` } : {},
          },
          spaceBefore: {
            default: null,
            parseHTML: (el) => {
              const v = el.style.marginTop;
              return v !== undefined && v !== "" ? v : null;
            },
            renderHTML: (attrs) =>
              attrs.spaceBefore !== null &&
              attrs.spaceBefore !== undefined &&
              attrs.spaceBefore !== ""
                ? { style: `margin-top: ${attrs.spaceBefore}` }
                : {},
          },
          spaceAfter: {
            default: null,
            parseHTML: (el) => {
              const v = el.style.marginBottom;
              return v !== undefined && v !== "" ? v : null;
            },
            renderHTML: (attrs) =>
              attrs.spaceAfter !== null &&
              attrs.spaceAfter !== undefined &&
              attrs.spaceAfter !== ""
                ? { style: `margin-bottom: ${attrs.spaceAfter}` }
                : {},
          },
          backgroundColor: {
            default: null,
            parseHTML: (el) => el.style.backgroundColor || null,
            renderHTML: (attrs) =>
              attrs.backgroundColor
                ? {
                    style: `background-color: ${attrs.backgroundColor}; padding: 3px 6px`,
                  }
                : {},
          },
          borderPreset: {
            default: "none",
            parseHTML: (el) => el.getAttribute("data-border-preset") || "none",
            renderHTML: (attrs) => {
              if (!attrs.borderPreset || attrs.borderPreset === "none") return {};
              const dummy = buildParagraphStyleAttr({
                borderPreset: attrs.borderPreset,
              });
              return {
                "data-border-preset": attrs.borderPreset,
                style: dummy,
              };
            },
          },
          tabStops: {
            default: null,
            parseHTML: (el) => parseTabStopsAttr(el),
            renderHTML: (attrs) => {
              if (!Array.isArray(attrs.tabStops) || attrs.tabStops.length === 0) {
                return {};
              }
              return { "data-tab-stops": JSON.stringify(attrs.tabStops) };
            },
          },
          captionLabel: {
            default: null,
            parseHTML: (el) => el.getAttribute("data-caption-label") || null,
            renderHTML: (attrs) =>
              attrs.captionLabel
                ? { "data-caption-label": String(attrs.captionLabel) }
                : {},
          },
          docxIndex: {
            default: null,
            parseHTML: (el) => {
              const raw = el.getAttribute("data-docx-index");
              if (raw === null || raw === "") return null;
              const n = Number(raw);
              return Number.isFinite(n) ? n : null;
            },
            renderHTML: (attrs) =>
              attrs.docxIndex !== null && attrs.docxIndex !== undefined
                ? { "data-docx-index": String(attrs.docxIndex) }
                : {},
          },
        },
      },
    ];
  },

  addCommands() {
    return {
      setLineHeight:
        (lineHeight: string | null) =>
        ({ commands }) => {
          const okP = commands.updateAttributes("paragraph", { lineHeight });
          const okH = commands.updateAttributes("heading", { lineHeight });
          return okP || okH;
        },
      setParagraphSpacing:
        (opts) =>
        ({ state, commands }) => {
          const nodeName = state.selection.$from.parent.type.name;
          return commands.updateAttributes(nodeName, opts);
        },
      setParagraphShading:
        (color) =>
        ({ state, commands }) => {
          const nodeName = state.selection.$from.parent.type.name;
          return commands.updateAttributes(nodeName, { backgroundColor: color });
        },
      setParagraphBorder:
        (preset) =>
        ({ state, commands }) => {
          const nodeName = state.selection.$from.parent.type.name;
          return commands.updateAttributes(nodeName, { borderPreset: preset });
        },
      setTabStops:
        (stops) =>
        ({ state, commands }) => {
          const nodeName = state.selection.$from.parent.type.name;
          const sorted = [...stops].sort((a, b) => a.posCm - b.posCm);
          return commands.updateAttributes(nodeName, {
            tabStops: sorted.length > 0 ? sorted : null,
          });
        },
      toggleFirstLineIndent:
        () =>
        ({ state, commands }) => {
          const node = state.selection.$from.parent;
          const current = parsePtValue(node.attrs.textIndent as string | null);
          const next = current >= 10 ? null : "36pt";
          return commands.updateAttributes(node.type.name, { textIndent: next });
        },
      increaseIndent:
        () =>
        ({ state, commands }) => {
          const node = state.selection.$from.parent;
          const current = parsePtValue(node.attrs.marginLeft as string | null);
          const next = Math.min(180, current + 24);
          return commands.updateAttributes(node.type.name, {
            marginLeft: `${next}pt`,
          });
        },
      decreaseIndent:
        () =>
        ({ state, commands }) => {
          const node = state.selection.$from.parent;
          const current = parsePtValue(node.attrs.marginLeft as string | null);
          const next = Math.max(0, current - 24);
          return commands.updateAttributes(node.type.name, {
            marginLeft: next === 0 ? null : `${next}pt`,
          });
        },
      transformSelectionCase:
        (mode) =>
        ({ state, dispatch }) => {
          const { from, to, empty } = state.selection;
          if (empty) return false;
          const tr = state.tr;
          const replacements: Array<{ start: number; end: number; text: string; marks: readonly import("@tiptap/pm/model").Mark[] }> = [];

          state.doc.nodesBetween(from, to, (node, pos) => {
            if (!node.isText || !node.text) return;
            const start = Math.max(from, pos);
            const end = Math.min(to, pos + node.text.length);
            if (start >= end) return;
            const slice = node.text.slice(start - pos, end - pos);
            replacements.push({
              start,
              end,
              text: applyTextCase(slice, mode),
              marks: node.marks,
            });
          });

          if (replacements.length === 0) return false;
          if (dispatch) {
            for (let i = replacements.length - 1; i >= 0; i--) {
              const r = replacements[i];
              tr.replaceWith(r.start, r.end, state.schema.text(r.text, r.marks));
            }
            dispatch(tr);
          }
          return true;
        },
    };
  },
});

export const PageBreak = Node.create({
  name: "pageBreak",
  group: "block",
  atom: true,
  selectable: true,

  parseHTML() {
    return [{ tag: 'div[data-page-break="true"]' }];
  },

  renderHTML() {
    return ["div", { "data-page-break": "true" }];
  },

  addCommands() {
    return {
      insertPageBreak:
        () =>
        ({ commands }) =>
          commands.insertContent({ type: this.name }),
    };
  },

  addKeyboardShortcuts() {
    return {
      "Mod-Enter": () => this.editor.commands.insertPageBreak(),
    };
  },
});

export const DocxShape = Node.create({
  name: "docxShape",
  group: "block",
  atom: true,
  selectable: true,
  draggable: true,

  addAttributes() {
    return {
      shapeType: {
        default: "rect",
        parseHTML: (el) => el.getAttribute("data-shape-type") || "rect",
        renderHTML: (attrs) => ({ "data-shape-type": attrs.shapeType }),
      },
      width: {
        default: 240,
        parseHTML: (el) => Number(el.getAttribute("data-width")) || 240,
        renderHTML: (attrs) => ({ "data-width": String(attrs.width) }),
      },
      height: {
        default: 90,
        parseHTML: (el) => Number(el.getAttribute("data-height")) || 90,
        renderHTML: (attrs) => ({ "data-height": String(attrs.height) }),
      },
      fillColor: {
        default: "#EFF6FF",
        parseHTML: (el) => el.getAttribute("data-fill") || "#EFF6FF",
        renderHTML: (attrs) => ({ "data-fill": attrs.fillColor }),
      },
      strokeColor: {
        default: "#2563EB",
        parseHTML: (el) => el.getAttribute("data-stroke") || "#2563EB",
        renderHTML: (attrs) => ({ "data-stroke": attrs.strokeColor }),
      },
      strokeWidth: {
        default: 1.5,
        parseHTML: (el) => Number(el.getAttribute("data-stroke-width")) || 1.5,
        renderHTML: (attrs) => ({
          "data-stroke-width": String(attrs.strokeWidth),
        }),
      },
      align: {
        default: "center",
        parseHTML: (el) => el.getAttribute("data-align") || "center",
        renderHTML: (attrs) => ({ "data-align": attrs.align }),
      },
      label: {
        default: "",
        parseHTML: (el) => el.getAttribute("data-label") || "",
        renderHTML: (attrs) => ({ "data-label": attrs.label }),
      },
      offsetX: {
        default: 0,
        parseHTML: (el) => Number(el.getAttribute("data-offset-x")) || 0,
        renderHTML: (attrs) => ({
          "data-offset-x": String(Number(attrs.offsetX) || 0),
        }),
      },
      offsetY: {
        default: 0,
        parseHTML: (el) => Number(el.getAttribute("data-offset-y")) || 0,
        renderHTML: (attrs) => ({
          "data-offset-y": String(Number(attrs.offsetY) || 0),
        }),
      },
      rotation: {
        default: 0,
        parseHTML: (el) => Number(el.getAttribute("data-rotation")) || 0,
        renderHTML: (attrs) => ({
          "data-rotation": String(Number(attrs.rotation) || 0),
        }),
      },
      wrapMode: {
        default: "front",
        parseHTML: (el) => el.getAttribute("data-wrap-mode") || "front",
        renderHTML: (attrs) => ({
          "data-wrap-mode": String(attrs.wrapMode || "front"),
        }),
      },
      strokeDash: {
        default: "solid",
        parseHTML: (el) => el.getAttribute("data-stroke-dash") || "solid",
        renderHTML: (attrs) => ({
          "data-stroke-dash": String(attrs.strokeDash || "solid"),
        }),
      },
    };
  },

  parseHTML() {
    return [{ tag: 'div[data-docx-shape="true"]' }];
  },

  renderHTML({ HTMLAttributes }) {
    return ["div", mergeAttributes({ "data-docx-shape": "true" }, HTMLAttributes)];
  },

  addNodeView() {
    return ReactNodeViewRenderer(ShapeNodeView);
  },

  addCommands() {
    return {
      insertDocxShape:
        (shapeType: DocxShapeType, overrides?: Partial<DocxShapeAttrs>) =>
        ({ state, dispatch, commands }) => {
          const base = DEFAULT_SHAPE_ATTRS[shapeType];
          const nodeAttrs = { ...base, ...overrides };
          const { $from } = state.selection;
          // Insert AFTER the active textblock so we never split a line like "Số: /BC-Đ1"
          if ($from.parent.isTextblock && $from.parent.textContent.length > 0 && $from.depth >= 1) {
            try {
              const afterPos = Math.min(state.doc.content.size, $from.after());
              const shapeNode = state.schema.nodes[this.name]?.create(nodeAttrs);
              if (shapeNode && dispatch) {
                const tr = state.tr.insert(afterPos, shapeNode);
                dispatch(tr.scrollIntoView());
                return true;
              }
            } catch {
              // Fallback cleanly to default insertContent below
            }
          }
          return commands.insertContent({
            type: this.name,
            attrs: nodeAttrs,
          });
        },
    };
  },
});

export const CustomImage = Image.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      widthPx: {
        default: null,
        parseHTML: (el) => {
          const attr = el.getAttribute("data-width-px");
          if (attr) return Number(attr) || null;
          if (el.style.width?.endsWith("px")) return parseFloat(el.style.width) || null;
          return null;
        },
        renderHTML: () => ({}),
      },
      heightPx: {
        default: null,
        parseHTML: (el) => {
          const attr = el.getAttribute("data-height-px");
          if (attr) return Number(attr) || null;
          if (el.style.height?.endsWith("px")) return parseFloat(el.style.height) || null;
          return null;
        },
        renderHTML: () => ({}),
      },
      align: {
        default: "left",
        parseHTML: (el) => el.getAttribute("data-align") || "left",
        renderHTML: () => ({}),
      },
      caption: {
        default: "",
        parseHTML: (el) => el.getAttribute("data-caption") || "",
        renderHTML: (attrs) =>
          attrs.caption ? { "data-caption": attrs.caption } : {},
      },
    };
  },

  renderHTML({ HTMLAttributes }) {
    const {
      widthPx,
      heightPx,
      align,
      caption,
      style: existingStyle,
      ...rest
    } = HTMLAttributes as Record<string, unknown>;

    const styleParts: string[] = [];
    if (typeof existingStyle === "string" && existingStyle) {
      styleParts.push(existingStyle);
    }
    if (widthPx) {
      styleParts.push(`width: ${widthPx}px`);
    }
    if (heightPx) {
      styleParts.push(`height: ${heightPx}px`);
    } else if (widthPx) {
      styleParts.push("height: auto");
    }
    const alignVal = (align as string) || "left";
    if (alignVal === "center") {
      styleParts.push("display: block; margin-left: auto; margin-right: auto");
    } else if (alignVal === "right") {
      styleParts.push("display: block; margin-left: auto; margin-right: 0");
    } else {
      styleParts.push("display: inline-block");
    }

    return [
      "img",
      {
        ...rest,
        "data-align": alignVal,
        ...(widthPx ? { "data-width-px": String(widthPx) } : {}),
        ...(heightPx ? { "data-height-px": String(heightPx) } : {}),
        ...(caption ? { "data-caption": String(caption) } : {}),
        ...(styleParts.length > 0 ? { style: styleParts.join("; ") } : {}),
      },
    ];
  },
});

function parseBorderSidesAttr(el: HTMLElement): CellSideBorders | null {
  const raw = el.getAttribute("data-border-sides");
  if (!raw) return null;
  try {
    return JSON.parse(raw) as CellSideBorders;
  } catch {
    return null;
  }
}

function findActiveTablePos(state: import("@tiptap/pm/state").EditorState): number | null {
  const { $from } = state.selection;
  for (let d = $from.depth; d > 0; d--) {
    if ($from.node(d).type.name === "table") {
      return $from.before(d);
    }
  }
  return null;
}

function getTableColWidthTotalPx(node: PMNode): number {
  const firstRow = node.firstChild;
  if (!firstRow) return 0;
  let total = 0;
  let allHaveWidth = true;
  for (let i = 0; i < firstRow.childCount; i++) {
    const cell = firstRow.child(i);
    const span = Math.max(1, Number(cell.attrs.colspan ?? 1) || 1);
    const colwidth = cell.attrs.colwidth as number[] | null | undefined;
    if (!Array.isArray(colwidth) || colwidth.length === 0) {
      allHaveWidth = false;
      break;
    }
    for (let k = 0; k < span; k++) {
      const w = colwidth[k] ?? 0;
      if (!w || w <= 0) {
        allHaveWidth = false;
        break;
      }
      total += w;
    }
  }
  return allHaveWidth ? Math.round(total) : 0;
}

class VnTableView implements NodeView {
  node: PMNode;
  cellMinWidth: number;
  view: EditorView;
  getPos: () => number | undefined;
  dom: HTMLDivElement;
  table: HTMLTableElement;
  colgroup: HTMLTableColElement;
  contentDOM: HTMLTableSectionElement;
  moveHandle: HTMLButtonElement;
  leftEdge: HTMLDivElement;
  guideLine: HTMLDivElement;
  dragTooltip: HTMLSpanElement;
  private isDragging = false;

  constructor(
    node: PMNode,
    cellMinWidth: number,
    view: EditorView,
    getPos: () => number | undefined
  ) {
    this.node = node;
    this.cellMinWidth = cellMinWidth;
    this.view = view;
    this.getPos = getPos;

    this.dom = document.createElement("div");
    this.dom.className = "tableWrapper vn-table-wrapper";

    this.moveHandle = document.createElement("button");
    this.moveHandle.type = "button";
    this.moveHandle.className = "vn-table-move-handle no-print";
    this.moveHandle.setAttribute("contenteditable", "false");
    this.moveHandle.title =
      "Nhấp chọn cả bảng · Kéo ngang để dịch vị trí bảng (tblInd)";
    this.moveHandle.textContent = "✥";
    this.dom.appendChild(this.moveHandle);

    this.leftEdge = document.createElement("div");
    this.leftEdge.className = "vn-table-left-edge no-print";
    this.leftEdge.setAttribute("contenteditable", "false");
    this.leftEdge.title = "Kéo cạnh trái để dịch bảng và đổi rộng cột 1";
    this.dom.appendChild(this.leftEdge);

    this.guideLine = document.createElement("div");
    this.guideLine.className = "vn-table-drag-guide no-print";
    this.guideLine.setAttribute("contenteditable", "false");
    this.dom.appendChild(this.guideLine);

    this.dragTooltip = document.createElement("span");
    this.dragTooltip.className = "vn-table-drag-tooltip no-print";
    this.dragTooltip.setAttribute("contenteditable", "false");
    this.dom.appendChild(this.dragTooltip);

    this.table = document.createElement("table");
    this.dom.appendChild(this.table);
    this.colgroup = document.createElement("colgroup");
    this.table.appendChild(this.colgroup);
    this.contentDOM = document.createElement("tbody");
    this.table.appendChild(this.contentDOM);

    this.applyTableAttrs(node);
    this.bindDragHandlers();
  }

  private getZoomScale(): number {
    if (this.table.offsetWidth > 0) {
      const s = this.table.getBoundingClientRect().width / this.table.offsetWidth;
      if (Number.isFinite(s) && s > 0.1) return s;
    }
    return 1;
  }

  private applyTableAttrs(node: PMNode) {
    const attrs = node.attrs;
    updateColumns(node, this.colgroup, this.table, this.cellMinWidth);

    const setOrDel = (k: string, v: string | null | undefined) => {
      if (v !== null && v !== undefined && v !== "") this.table.setAttribute(k, v);
      else this.table.removeAttribute(k);
    };

    const dataLayout = attrs.dataLayout as string | null;
    const wPxAttr = Number(attrs.tableWidthPx);
    const wPct = Number(attrs.tableWidthPct) || 100;
    const indPx = Number(attrs.tableIndentPx) || 0;
    const align = ((attrs.tableAlign as string) || "left").toLowerCase();
    const padV = attrs.cellPadV;
    const padH = attrs.cellPadH;
    const repeatHeader = Boolean(attrs.repeatHeaderRow);

    setOrDel("data-layout", dataLayout);
    setOrDel("data-table-width", String(wPct));
    setOrDel(
      "data-table-width-px",
      Number.isFinite(wPxAttr) && wPxAttr > 0 ? String(wPxAttr) : null
    );
    setOrDel("data-table-indent-px", indPx !== 0 ? String(indPx) : null);
    setOrDel("data-table-align", align !== "left" ? align : null);
    setOrDel(
      "data-cell-pad-v",
      padV !== null && padV !== undefined ? String(padV) : null
    );
    setOrDel(
      "data-cell-pad-h",
      padH !== null && padH !== undefined ? String(padH) : null
    );
    setOrDel("data-repeat-header", repeatHeader ? "true" : null);

    // Table width: honor explicit tableWidthPx, or sum of colwidths, never force 100% over explicit sizes
    const colTotalPx = getTableColWidthTotalPx(node);
    if (Number.isFinite(wPxAttr) && wPxAttr > 0) {
      this.table.style.width = `${wPxAttr}px`;
      this.table.style.minWidth = "";
    } else if (colTotalPx > 0) {
      this.table.style.width = `${colTotalPx}px`;
      this.table.style.minWidth = "";
    } else if (wPct !== 100) {
      this.table.style.width = `${wPct}%`;
      this.table.style.minWidth = "";
    } else {
      this.table.style.width = "100%";
      this.table.style.minWidth = "";
    }

    // Table horizontal offset (supports negative indents into left page margin!)
    if (indPx !== 0) {
      this.table.style.marginLeft = `${indPx}px`;
      this.table.style.marginRight = "";
    } else if (align === "center") {
      this.table.style.marginLeft = "auto";
      this.table.style.marginRight = "auto";
    } else if (align === "right") {
      this.table.style.marginLeft = "auto";
      this.table.style.marginRight = "0px";
    } else {
      this.table.style.marginLeft = "0px";
      this.table.style.marginRight = "";
    }

    if (padV !== null && padV !== undefined) {
      this.table.style.setProperty("--vn-cell-pad-v", `${padV}px`);
    } else {
      this.table.style.removeProperty("--vn-cell-pad-v");
    }
    if (padH !== null && padH !== undefined) {
      this.table.style.setProperty("--vn-cell-pad-h", `${padH}px`);
    } else {
      this.table.style.removeProperty("--vn-cell-pad-h");
    }

    this.syncHandlePositions(indPx);
  }

  private syncHandlePositions(indentPx: number) {
    // Use actual computed offsetLeft relative to wrapper when table is centered/right-aligned
    const align = ((this.node.attrs.tableAlign as string) || "left").toLowerCase();
    const useOffset = indentPx === 0 && (align === "center" || align === "right");
    const leftEdgePx = useOffset ? this.table.offsetLeft : indentPx;
    this.moveHandle.style.left = `${leftEdgePx - 22}px`;
    this.leftEdge.style.left = `${leftEdgePx - 4}px`;
  }

  private selectWholeTable() {
    const pos = this.getPos();
    if (pos === undefined) return;
    const tableNode = this.view.state.doc.nodeAt(pos);
    if (!tableNode || tableNode.childCount === 0) return;
    const firstRow = tableNode.child(0);
    const lastRow = tableNode.child(tableNode.childCount - 1);
    if (firstRow.childCount === 0 || lastRow.childCount === 0) return;
    const firstCellPos = pos + 2;
    let lastRowStart = pos + 1;
    for (let r = 0; r < tableNode.childCount - 1; r++) {
      lastRowStart += tableNode.child(r).nodeSize;
    }
    let lastCellOffset = 1;
    for (let c = 0; c < lastRow.childCount - 1; c++) {
      lastCellOffset += lastRow.child(c).nodeSize;
    }
    const lastCellPos = lastRowStart + lastCellOffset;
    try {
      const tr = this.view.state.tr.setSelection(
        CellSelection.create(this.view.state.doc, firstCellPos, lastCellPos)
      );
      this.view.dispatch(tr);
      this.view.focus();
    } catch {
      // Ignore if table selection cannot be created
    }
  }

  private bindDragHandlers() {
    // 1. Move Handle (✥): click selects entire table, drag moves tableIndentPx independently
    this.moveHandle.addEventListener("pointerdown", (e) => {
      if (e.button !== 0 || !this.view.editable) return;
      e.preventDefault();
      e.stopPropagation();

      const startX = e.clientX;
      const scale = this.getZoomScale();
      const origIndent = Number(this.node.attrs.tableIndentPx) || 0;
      let latestIndent = origIndent;
      let moved = false;

      const onMove = (ev: PointerEvent) => {
        const dxRaw = ev.clientX - startX;
        if (Math.abs(dxRaw) >= 3) moved = true;
        if (!moved) return;

        this.isDragging = true;
        const dx = Math.round(dxRaw / scale);
        latestIndent = Math.max(-160, Math.min(360, origIndent + dx));
        this.table.style.marginLeft = `${latestIndent}px`;
        this.table.style.marginRight = "";
        this.moveHandle.style.left = `${latestIndent - 22}px`;
        this.leftEdge.style.left = `${latestIndent - 4}px`;

        this.guideLine.style.display = "block";
        this.guideLine.style.left = `${latestIndent}px`;
        this.dragTooltip.style.display = "block";
        this.dragTooltip.style.left = `${latestIndent}px`;
        this.dragTooltip.textContent = `tblInd: ${(latestIndent / CM_TO_PX).toFixed(2)} cm`;
      };

      const onUp = () => {
        window.removeEventListener("pointermove", onMove);
        window.removeEventListener("pointerup", onUp);
        this.guideLine.style.display = "none";
        this.dragTooltip.style.display = "none";
        this.isDragging = false;

        if (!moved) {
          this.selectWholeTable();
          return;
        }
        const pos = this.getPos();
        if (pos === undefined) return;
        const curNode = this.view.state.doc.nodeAt(pos);
        if (!curNode || curNode.type.name !== "table") return;
        this.view.dispatch(
          this.view.state.tr.setNodeMarkup(pos, undefined, {
            ...curNode.attrs,
            tableIndentPx: latestIndent,
            tableAlign: "left",
          })
        );
      };

      window.addEventListener("pointermove", onMove);
      window.addEventListener("pointerup", onUp);
    });

    // 2. Left edge drag: adjusts tableIndentPx AND column 0 width on THIS table only
    this.leftEdge.addEventListener("pointerdown", (e) => {
      if (e.button !== 0 || !this.view.editable) return;
      e.preventDefault();
      e.stopPropagation();

      const startX = e.clientX;
      const scale = this.getZoomScale();
      const origIndent = Number(this.node.attrs.tableIndentPx) || 0;
      const firstRowEl = this.table.querySelector("tr");
      const firstCellEl = firstRowEl?.children[0] as HTMLElement | undefined;
      const origCol0W = firstCellEl
        ? Math.max(
            this.cellMinWidth,
            Math.round(firstCellEl.getBoundingClientRect().width / scale)
          )
        : 120;
      let latestIndent = origIndent;
      let latestCol0W = origCol0W;

      const onMove = (ev: PointerEvent) => {
        const dx = Math.round((ev.clientX - startX) / scale);
        const clampedDx = Math.max(-160 - origIndent, Math.min(origCol0W - this.cellMinWidth, dx));
        latestIndent = origIndent + clampedDx;
        latestCol0W = Math.max(this.cellMinWidth, origCol0W - clampedDx);

        this.table.style.marginLeft = `${latestIndent}px`;
        this.table.style.marginRight = "";
        this.moveHandle.style.left = `${latestIndent - 22}px`;
        this.leftEdge.style.left = `${latestIndent - 4}px`;
        this.guideLine.style.display = "block";
        this.guideLine.style.left = `${latestIndent}px`;
        this.dragTooltip.style.display = "block";
        this.dragTooltip.style.left = `${latestIndent}px`;
        this.dragTooltip.textContent = `Cột 1: ${latestCol0W} px · tblInd: ${(latestIndent / CM_TO_PX).toFixed(2)} cm`;
      };

      const onUp = () => {
        window.removeEventListener("pointermove", onMove);
        window.removeEventListener("pointerup", onUp);
        this.guideLine.style.display = "none";
        this.dragTooltip.style.display = "none";

        const pos = this.getPos();
        if (pos === undefined) return;
        const tableNode = this.view.state.doc.nodeAt(pos);
        if (!tableNode || tableNode.type.name !== "table") return;

        const tr = this.view.state.tr;
        tr.setNodeMarkup(pos, undefined, {
          ...tableNode.attrs,
          tableIndentPx: latestIndent,
          tableAlign: "left",
          tableWidthPx: null,
        });
        let rowOffset = pos + 1;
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
                colwidth: [latestCol0W],
              });
            }
            colCursor += span;
            cellOffset += cellNode.nodeSize;
          }
          rowOffset += rowNode.nodeSize;
        }
        this.view.dispatch(tr);
      };

      window.addEventListener("pointermove", onMove);
      window.addEventListener("pointerup", onUp);
    });
  }

  update(node: PMNode): boolean {
    if (node.type !== this.node.type) return false;
    this.node = node;
    if (!this.isDragging) {
      this.applyTableAttrs(node);
    }
    return true;
  }

  stopEvent(event: Event): boolean {
    const target = event.target as HTMLElement | null;
    if (!target) return false;
    return (
      target === this.moveHandle ||
      this.moveHandle.contains(target) ||
      target === this.leftEdge ||
      this.leftEdge.contains(target)
    );
  }

  ignoreMutation(mutation: ViewMutationRecord): boolean {
    const target = mutation.target;
    const isInsideWrapper = this.dom.contains(target);
    const isInsideContent = this.contentDOM.contains(target);
    if (isInsideWrapper && !isInsideContent) {
      return (
        mutation.type === "attributes" ||
        mutation.type === "childList" ||
        mutation.type === "characterData"
      );
    }
    return false;
  }
}

export const CustomTable = Table.extend({
  addAttributes() {
    return {
      ...this.parent?.(),
      dataLayout: {
        default: null,
        parseHTML: (el) => el.getAttribute("data-layout") || null,
        renderHTML: (attrs) =>
          attrs.dataLayout ? { "data-layout": attrs.dataLayout } : {},
      },
      tableWidthPct: {
        default: 100,
        parseHTML: (el) => {
          const val = el.getAttribute("data-table-width");
          return val ? Number(val) || 100 : 100;
        },
        renderHTML: () => ({}),
      },
      tableWidthPx: {
        default: null,
        parseHTML: (el) => {
          const val = el.getAttribute("data-table-width-px");
          return val ? Number(val) || null : null;
        },
        renderHTML: () => ({}),
      },
      tableIndentPx: {
        default: 0,
        parseHTML: (el) => {
          const val = el.getAttribute("data-table-indent-px");
          if (val !== null && val !== "") {
            const n = Number(val);
            return Number.isFinite(n) ? n : 0;
          }
          const ml = el.style.marginLeft;
          if (ml?.endsWith("px")) {
            const n = parseFloat(ml);
            return Number.isFinite(n) ? n : 0;
          }
          return 0;
        },
        renderHTML: () => ({}),
      },
      tableAlign: {
        default: "left",
        parseHTML: (el) => {
          const raw = (el.getAttribute("data-table-align") || "").toLowerCase();
          if (raw === "center" || raw === "right") return raw;
          if (
            el.style.marginLeft === "auto" &&
            el.style.marginRight === "auto"
          ) {
            return "center";
          }
          if (el.style.marginLeft === "auto") return "right";
          return "left";
        },
        renderHTML: () => ({}),
      },
      cellPadV: {
        default: null,
        parseHTML: (el) => {
          const val = el.getAttribute("data-cell-pad-v");
          if (val !== null && val !== "") {
            const n = Number(val);
            return Number.isFinite(n) ? n : null;
          }
          return null;
        },
        renderHTML: () => ({}),
      },
      cellPadH: {
        default: null,
        parseHTML: (el) => {
          const val = el.getAttribute("data-cell-pad-h");
          if (val !== null && val !== "") {
            const n = Number(val);
            return Number.isFinite(n) ? n : null;
          }
          return null;
        },
        renderHTML: () => ({}),
      },
      cellPaddingPx: {
        default: 6,
        parseHTML: (el) => {
          const val = el.getAttribute("data-cell-padding");
          return val ? Number(val) || 6 : 6;
        },
        renderHTML: (attrs) => ({
          "data-cell-padding": String(Number(attrs.cellPaddingPx) || 6),
        }),
      },
      repeatHeaderRow: {
        default: false,
        parseHTML: (el) => el.getAttribute("data-repeat-header") === "true",
        renderHTML: (attrs) =>
          attrs.repeatHeaderRow ? { "data-repeat-header": "true" } : {},
      },
      docxIndex: {
        default: null,
        parseHTML: (el) => {
          const raw = el.getAttribute("data-docx-index");
          if (raw === null || raw === "") return null;
          const n = Number(raw);
          return Number.isFinite(n) ? n : null;
        },
        renderHTML: (attrs) =>
          attrs.docxIndex !== null && attrs.docxIndex !== undefined
            ? { "data-docx-index": String(attrs.docxIndex) }
            : {},
      },
    };
  },

  addNodeView() {
    return ({ node, view, getPos }) =>
      new VnTableView(node, this.options.cellMinWidth, view, getPos);
  },

  renderHTML({ HTMLAttributes }) {
    const {
      dataLayout,
      tableWidthPct,
      tableWidthPx,
      tableIndentPx,
      tableAlign,
      cellPadV,
      cellPadH,
      cellPaddingPx,
      repeatHeaderRow,
      style: existingStyle,
      ...rest
    } = HTMLAttributes as Record<string, unknown>;

    const styles: string[] = [];
    if (typeof existingStyle === "string" && existingStyle) {
      styles.push(existingStyle);
    }
    const wPx = Number(tableWidthPx);
    const wPct = Number(tableWidthPct) || 100;
    if (Number.isFinite(wPx) && wPx > 0) {
      styles.push(`width: ${wPx}px`);
    } else if (wPct !== 100) {
      styles.push(`width: ${wPct}%`);
    }
    const indPx = Number(tableIndentPx) || 0;
    const align = ((tableAlign as string) || "left").toLowerCase();
    if (indPx !== 0) {
      styles.push(`margin-left: ${indPx}px`);
    } else if (align === "center") {
      styles.push("margin-left: auto; margin-right: auto");
    } else if (align === "right") {
      styles.push("margin-left: auto; margin-right: 0px");
    }
    if (cellPadV !== null && cellPadV !== undefined) {
      styles.push(`--vn-cell-pad-v: ${cellPadV}px`);
    }
    if (cellPadH !== null && cellPadH !== undefined) {
      styles.push(`--vn-cell-pad-h: ${cellPadH}px`);
    }

    return [
      "table",
      {
        ...rest,
        ...(dataLayout ? { "data-layout": String(dataLayout) } : {}),
        "data-table-width": String(wPct),
        ...(Number.isFinite(wPx) && wPx > 0 ? { "data-table-width-px": String(wPx) } : {}),
        ...(indPx !== 0 ? { "data-table-indent-px": String(indPx) } : {}),
        ...(align !== "left" ? { "data-table-align": align } : {}),
        ...(cellPadV !== null && cellPadV !== undefined ? { "data-cell-pad-v": String(cellPadV) } : {}),
        ...(cellPadH !== null && cellPadH !== undefined ? { "data-cell-pad-h": String(cellPadH) } : {}),
        ...(cellPaddingPx !== undefined ? { "data-cell-padding": String(cellPaddingPx) } : {}),
        ...(repeatHeaderRow ? { "data-repeat-header": "true" } : {}),
        ...(styles.length > 0 ? { style: styles.join("; ") } : {}),
      },
      ["tbody", 0],
    ];
  },

  addCommands() {
    return {
      ...this.parent?.(),
      toggleTableBorderless:
        () =>
        ({ state, dispatch }) => {
          const pos = findActiveTablePos(state);
          if (pos === null) return false;
          const node = state.doc.nodeAt(pos);
          if (!node) return false;
          const nextLayout = node.attrs.dataLayout ? null : "borderless";
          if (dispatch) {
            const tr = state.tr.setNodeMarkup(pos, undefined, {
              ...node.attrs,
              dataLayout: nextLayout,
            });
            // Also clear per-cell border overrides when toggling table-level mode
            node.descendants((child, offset) => {
              if (child.type.name === "tableCell" || child.type.name === "tableHeader") {
                if (child.attrs.borderSides) {
                  tr.setNodeMarkup(pos + 1 + offset, undefined, {
                    ...child.attrs,
                    borderSides: null,
                  });
                }
              }
            });
            dispatch(tr);
          }
          return true;
        },

      setTableProperties:
        (opts) =>
        ({ state, dispatch }) => {
          const { tablePos, ...rest } = opts;
          const pos = tablePos ?? findActiveTablePos(state);
          if (pos === null) return false;
          const node = state.doc.nodeAt(pos);
          if (!node || node.type.name !== "table") return false;
          if (dispatch) {
            dispatch(
              state.tr.setNodeMarkup(pos, undefined, {
                ...node.attrs,
                ...rest,
              })
            );
          }
          return true;
        },

      setTableIndent:
        (indentPx, tablePos) =>
        ({ state, dispatch }) => {
          const pos = tablePos ?? findActiveTablePos(state);
          if (pos === null) return false;
          const node = state.doc.nodeAt(pos);
          if (!node || node.type.name !== "table") return false;
          if (dispatch) {
            dispatch(
              state.tr.setNodeMarkup(pos, undefined, {
                ...node.attrs,
                tableIndentPx: Math.round(indentPx),
                tableAlign: "left",
              })
            );
          }
          return true;
        },

      selectTableAt:
        (tablePos) =>
        ({ state, dispatch }) => {
          const tableNode = state.doc.nodeAt(tablePos);
          if (!tableNode || tableNode.type.name !== "table" || tableNode.childCount === 0) {
            return false;
          }
          const firstCellPos = tablePos + 2;
          let lastRowStart = tablePos + 1;
          for (let r = 0; r < tableNode.childCount - 1; r++) {
            lastRowStart += tableNode.child(r).nodeSize;
          }
          const lastRow = tableNode.child(tableNode.childCount - 1);
          let lastCellOffset = 1;
          for (let c = 0; c < lastRow.childCount - 1; c++) {
            lastCellOffset += lastRow.child(c).nodeSize;
          }
          if (dispatch) {
            dispatch(
              state.tr.setSelection(
                CellSelection.create(state.doc, firstCellPos, lastRowStart + lastCellOffset)
              )
            );
          }
          return true;
        },

      equalizeColumnWidths:
        () =>
        ({ state, dispatch }) => {
          const pos = findActiveTablePos(state);
          if (pos === null) return false;
          const tableNode = state.doc.nodeAt(pos);
          if (!tableNode || tableNode.childCount === 0) return false;
          const firstRow = tableNode.child(0);
          let cols = 0;
          for (let c = 0; c < firstRow.childCount; c++) {
            cols += Number(firstRow.child(c).attrs.colspan ?? 1) || 1;
          }
          if (cols === 0) return false;
          const equalPct = `${Math.round((1000 / cols)) / 10}%`;
          if (dispatch) {
            const tr = state.tr;
            tableNode.descendants((child, offset) => {
              if (child.type.name === "tableCell" || child.type.name === "tableHeader") {
                const span = Number(child.attrs.colspan ?? 1) || 1;
                tr.setNodeMarkup(pos + 1 + offset, undefined, {
                  ...child.attrs,
                  colwidth: null,
                  cellWidth: span === 1 ? equalPct : null,
                });
              }
            });
            dispatch(tr);
          }
          return true;
        },

      setCellVerticalAlign:
        (align) =>
        ({ state, commands }) => {
          const okCell = commands.updateAttributes("tableCell", {
            verticalAlign: align,
          });
          const okHeader = commands.updateAttributes("tableHeader", {
            verticalAlign: align,
          });
          return okCell || okHeader || Boolean(findActiveTablePos(state));
        },

      setCellBackground:
        (color) =>
        ({ commands }) => {
          const okCell = commands.updateAttributes("tableCell", {
            backgroundColor: color,
          });
          const okHeader = commands.updateAttributes("tableHeader", {
            backgroundColor: color,
          });
          return okCell || okHeader;
        },

      applyTableBorderPreset:
        (preset, color = "#64748b", widthPx = 1) =>
        ({ state, dispatch }) => {
          const pos = findActiveTablePos(state);
          if (pos === null) return false;
          const tableNode = state.doc.nodeAt(pos);
          if (!tableNode) return false;
          const solid = `${widthPx}px solid ${color}`;
          const none = "none";

          if (dispatch) {
            const tr = state.tr;
            const tableNextLayout = preset === "none" ? "borderless" : null;
            tr.setNodeMarkup(pos, undefined, {
              ...tableNode.attrs,
              dataLayout: tableNextLayout,
            });

            const numRows = tableNode.childCount;
            let rowOffset = pos + 1;
            for (let r = 0; r < numRows; r++) {
              const row = tableNode.child(r);
              const numCells = row.childCount;
              let cellOffset = rowOffset + 1;
              for (let c = 0; c < numCells; c++) {
                const cell = row.child(c);
                let sides: CellSideBorders | null = null;
                if (preset === "all") {
                  sides = { top: solid, right: solid, bottom: solid, left: solid };
                } else if (preset === "none") {
                  sides = { top: none, right: none, bottom: none, left: none };
                } else if (preset === "outer") {
                  sides = {
                    top: r === 0 ? solid : none,
                    bottom: r === numRows - 1 ? solid : none,
                    left: c === 0 ? solid : none,
                    right: c === numCells - 1 ? solid : none,
                  };
                } else if (preset === "horizontal") {
                  sides = { top: solid, bottom: solid, left: none, right: none };
                } else if (preset === "top") {
                  sides = { ...((cell.attrs.borderSides as CellSideBorders) || {}), top: solid };
                } else if (preset === "bottom") {
                  sides = { ...((cell.attrs.borderSides as CellSideBorders) || {}), bottom: solid };
                } else if (preset === "left") {
                  sides = { ...((cell.attrs.borderSides as CellSideBorders) || {}), left: solid };
                } else if (preset === "right") {
                  sides = { ...((cell.attrs.borderSides as CellSideBorders) || {}), right: solid };
                }

                tr.setNodeMarkup(cellOffset, undefined, {
                  ...cell.attrs,
                  borderSides: sides,
                });
                cellOffset += cell.nodeSize;
              }
              rowOffset += row.nodeSize;
            }
            dispatch(tr);
          }
          return true;
        },
    };
  },
});

function mergeCellAttrs(
  attributes: Record<string, unknown>
): { style?: string; "data-border-sides"?: string } {
  const parts: string[] = [];
  const colwidth = attributes.colwidth as number[] | null | undefined;
  const hasColwidth = Array.isArray(colwidth) && colwidth.some((w) => w > 0);
  if (
    !hasColwidth &&
    typeof attributes.cellWidth === "string" &&
    attributes.cellWidth
  ) {
    parts.push(`width: ${attributes.cellWidth}`);
  }
  if (
    typeof attributes.backgroundColor === "string" &&
    attributes.backgroundColor
  ) {
    parts.push(`background-color: ${attributes.backgroundColor}`);
  }
  if (typeof attributes.verticalAlign === "string" && attributes.verticalAlign) {
    parts.push(`vertical-align: ${attributes.verticalAlign}`);
  }
  if (typeof attributes.cellPaddingCss === "string" && attributes.cellPaddingCss) {
    parts.push(`padding: ${attributes.cellPaddingCss}`);
  }
  const borders = attributes.borderSides as CellSideBorders | null | undefined;
  if (borders) {
    if (borders.top) parts.push(`border-top: ${borders.top}`);
    if (borders.right) parts.push(`border-right: ${borders.right}`);
    if (borders.bottom) parts.push(`border-bottom: ${borders.bottom}`);
    if (borders.left) parts.push(`border-left: ${borders.left}`);
  }
  const out: { style?: string; "data-border-sides"?: string } = {};
  if (parts.length > 0) out.style = parts.join("; ");
  if (borders) out["data-border-sides"] = JSON.stringify(borders);
  return out;
}

const cellExtraAttributes = {
  cellWidth: {
    default: null,
    parseHTML: (el: HTMLElement) => el.style.width || null,
    renderHTML: () => ({}),
  },
  cellPaddingCss: {
    default: null,
    parseHTML: (el: HTMLElement) =>
      el.getAttribute("data-cell-padding-css") || el.style.padding || null,
    renderHTML: () => ({}),
  },
  backgroundColor: {
    default: null,
    parseHTML: (el: HTMLElement) => el.style.backgroundColor || null,
    renderHTML: () => ({}),
  },
  verticalAlign: {
    default: null,
    parseHTML: (el: HTMLElement) => el.style.verticalAlign || null,
    renderHTML: () => ({}),
  },
  borderSides: {
    default: null,
    parseHTML: (el: HTMLElement) => parseBorderSidesAttr(el),
    renderHTML: () => ({}),
  },
};

export const CustomTableCell = TableCell.extend({
  addAttributes() {
    return { ...this.parent?.(), ...cellExtraAttributes };
  },
  renderHTML({ HTMLAttributes }) {
    const merged = mergeCellAttrs(HTMLAttributes);
    const {
      cellWidth: _w,
      cellPaddingCss: _cp,
      backgroundColor: _b,
      verticalAlign: _v,
      borderSides: _bs,
      style: existingStyle,
      ...rest
    } = HTMLAttributes;
    const finalStyle = [existingStyle, merged.style].filter(Boolean).join("; ");
    return [
      "td",
      {
        ...rest,
        ...(finalStyle ? { style: finalStyle } : {}),
        ...(merged["data-border-sides"]
          ? { "data-border-sides": merged["data-border-sides"] }
          : {}),
      },
      0,
    ];
  },
});

export const CustomTableHeader = TableHeader.extend({
  addAttributes() {
    return { ...this.parent?.(), ...cellExtraAttributes };
  },
  renderHTML({ HTMLAttributes }) {
    const merged = mergeCellAttrs(HTMLAttributes);
    const {
      cellWidth: _w,
      cellPaddingCss: _cp,
      backgroundColor: _b,
      verticalAlign: _v,
      borderSides: _bs,
      style: existingStyle,
      ...rest
    } = HTMLAttributes;
    const finalStyle = [existingStyle, merged.style].filter(Boolean).join("; ");
    return [
      "th",
      {
        ...rest,
        ...(finalStyle ? { style: finalStyle } : {}),
        ...(merged["data-border-sides"]
          ? { "data-border-sides": merged["data-border-sides"] }
          : {}),
      },
      0,
    ];
  },
});

export const TabHandler = Extension.create({
  name: "tabHandler",

  addKeyboardShortcuts() {
    return {
      Tab: () => {
        const { editor } = this;
        if (editor.isActive("table")) {
          const moved = editor.commands.goToNextCell();
          if (!moved) {
            // Word behavior: pressing Tab in the last cell appends a new row and moves into it
            editor.commands.addRowAfter();
            editor.commands.goToNextCell();
          }
          return true;
        }
        if (editor.isActive("listItem")) {
          return editor.commands.sinkListItem("listItem") || true;
        }
        const { selection } = editor.state;
        const { $from, empty } = selection;
        if (empty && $from.parentOffset === 0) {
          const hasFirstLine = Boolean($from.parent.attrs.textIndent);
          if (!hasFirstLine) {
            return editor.commands.updateAttributes($from.parent.type.name, {
              textIndent: "36pt",
            });
          }
          return editor.commands.increaseIndent();
        }
        // Mid-paragraph: insert a real Tab Stop node (using next configured leader if any)
        const stops = ($from.parent.attrs.tabStops as TabStopDef[] | null) ?? [];
        const approxLeader = stops.length > 0 ? stops[0].leader : "none";
        const approxPos = stops.length > 0 ? stops[0].posCm : undefined;
        return editor.commands.insertTabStopChar({
          leader: approxLeader,
          posCm: approxPos,
        });
      },
      "Shift-Tab": () => {
        const { editor } = this;
        if (editor.isActive("table")) {
          return editor.commands.goToPreviousCell() || true;
        }
        if (editor.isActive("listItem")) {
          return editor.commands.liftListItem("listItem") || true;
        }
        const { $from } = editor.state.selection;
        if ($from.parent.attrs.textIndent) {
          return editor.commands.updateAttributes($from.parent.type.name, {
            textIndent: null,
          });
        }
        return editor.commands.decreaseIndent() || true;
      },
    };
  },
});

const TabInvisibleNode = new InvisibleNode({
  type: "tab",
  predicate: (node) => node.type.name === "tabChar",
  position: (_node, pos) => pos,
  content: "→",
});

// ---- Phase 2B Extensions: Equation, Bookmark, FootnoteRef, ListStyle ----

function computeMathmlFallback(latex: string, omml: string): string {
  try {
    const source = omml?.trim()
      ? omml.includes("<m:oMath")
        ? omml
        : `<m:oMath>${omml}</m:oMath>`
      : latex?.trim()
        ? `<m:oMath>${latexToOmml(latex)}</m:oMath>`
        : "";
    return source ? ommlToMathML(source) : "";
  } catch {
    return "";
  }
}

export const DocxEquation = Node.create({
  name: "docxEquation",
  inline: true,
  group: "inline",
  atom: true,
  selectable: true,

  addAttributes() {
    return {
      latex: { default: "" },
      omml: { default: "" },
      // Tiptap otherwise merges a literal mathml="..." attribute over getAttrs.
      mathml: { default: "", parseHTML: () => null, rendered: false },
      display: { default: "inline" },
    };
  },

  parseHTML() {
    return [
      {
        tag: "span[data-docx-equation]",
        getAttrs: (el) => {
          const dom = el as HTMLElement;
          const latex = dom.getAttribute("data-latex") || dom.textContent || "";
          const omml = dom.getAttribute("data-omml") || "";
          const display =
            dom.getAttribute("data-display") === "block" ? "block" : "inline";
          const mathml = sanitizeMathml(
            dom.querySelector("math")?.outerHTML || computeMathmlFallback(latex, omml)
          );
          return { latex, omml, mathml, display };
        },
      },
    ];
  },

  renderHTML({ HTMLAttributes }) {
    const latex = String(HTMLAttributes.latex ?? "");
    const omml = String(HTMLAttributes.omml ?? "");
    const display = HTMLAttributes.display === "block" ? "block" : "inline";
    return [
      "span",
      mergeAttributes({
        "data-docx-equation": "true",
        "data-latex": latex,
        "data-omml": omml,
        "data-display": display,
        class:
          display === "block"
            ? "vn-docx-equation vn-docx-eq-block"
            : "vn-docx-equation",
      }),
      latex,
    ];
  },

  addNodeView() {
    return ({ node, getPos }) => {
      const dom = document.createElement("span");
      dom.contentEditable = "false";
      dom.title = "Nhấp đúp để chỉnh sửa công thức";

      const sync = (n: PMNode) => {
        const latex = String(n.attrs.latex ?? "");
        const omml = String(n.attrs.omml ?? "");
        const display = n.attrs.display === "block" ? "block" : "inline";
        const mathml = sanitizeMathml(
          String(n.attrs.mathml ?? "") || computeMathmlFallback(latex, omml)
        );
        dom.className =
          display === "block"
            ? "vn-docx-equation vn-docx-eq-block"
            : "vn-docx-equation";
        dom.setAttribute("data-docx-equation", "true");
        dom.setAttribute("data-latex", latex);
        dom.setAttribute("data-display", display);
        if (mathml) {
          dom.innerHTML = mathml;
        } else {
          dom.textContent = latex || "[Công thức]";
        }
      };

      sync(node);

      const handleDblClick = (e: MouseEvent) => {
        e.preventDefault();
        e.stopPropagation();
        const pos = typeof getPos === "function" ? getPos() : undefined;
        if (typeof pos !== "number") return;
        window.dispatchEvent(
          new CustomEvent("vn-docx:edit-equation", {
            detail: {
              pos,
              latex: String(node.attrs.latex ?? ""),
              omml: String(node.attrs.omml ?? ""),
              display: node.attrs.display === "block" ? "block" : "inline",
            },
          })
        );
      };
      dom.addEventListener("dblclick", handleDblClick);

      let currentNode = node;
      return {
        dom,
        update(updatedNode: PMNode) {
          if (updatedNode.type !== currentNode.type) return false;
          currentNode = updatedNode;
          sync(updatedNode);
          return true;
        },
        destroy() {
          dom.removeEventListener("dblclick", handleDblClick);
        },
      };
    };
  },

  addCommands() {
    return {
      insertDocxEquation:
        (attrs) =>
        ({ commands }) =>
          commands.insertContent({
            type: this.name,
            attrs: {
              latex: attrs.latex,
              omml: attrs.omml,
              mathml: attrs.mathml,
              display: attrs.display ?? "inline",
            },
          }),
      updateDocxEquationAt:
        (pos, attrs) =>
        ({ state, dispatch }) => {
          const target = state.doc.nodeAt(pos);
          if (!target || target.type.name !== this.name) return false;
          if (dispatch) {
            const tr = state.tr.setNodeMarkup(pos, undefined, {
              ...target.attrs,
              latex: attrs.latex,
              omml: attrs.omml,
              mathml: attrs.mathml,
              display: attrs.display ?? target.attrs.display,
            });
            dispatch(tr);
          }
          return true;
        },
    };
  },
});

export const DocxBookmark = Mark.create({
  name: "docxBookmark",
  inclusive: false,

  addAttributes() {
    return {
      name: {
        default: "",
        parseHTML: (el) => el.getAttribute("data-docx-bookmark") || "",
        renderHTML: (attrs) =>
          attrs.name ? { "data-docx-bookmark": String(attrs.name) } : {},
      },
    };
  },

  parseHTML() {
    return [{ tag: "span[data-docx-bookmark]" }];
  },

  renderHTML({ HTMLAttributes }) {
    return [
      "span",
      mergeAttributes(HTMLAttributes, { class: "vn-docx-bookmark" }),
      0,
    ];
  },

  addCommands() {
    return {
      setDocxBookmark:
        (name: string) =>
        ({ commands }) =>
          commands.setMark(this.name, { name }),
      unsetDocxBookmark:
        () =>
        ({ commands }) =>
          commands.unsetMark(this.name),
    };
  },
});

export const DocxFootnoteRef = Node.create({
  name: "docxFootnoteRef",
  inline: true,
  group: "inline",
  atom: true,
  selectable: true,

  addAttributes() {
    return {
      noteId: { default: "" },
      kind: { default: "footnote" },
      marker: { default: "1" },
    };
  },

  parseHTML() {
    return [
      {
        tag: "sup[data-docx-note-ref]",
        getAttrs: (el) => {
          const dom = el as HTMLElement;
          return {
            noteId: dom.getAttribute("data-docx-note-ref") || "",
            kind:
              dom.getAttribute("data-note-kind") === "endnote"
                ? "endnote"
                : "footnote",
            marker: dom.textContent?.trim() || "1",
          };
        },
      },
    ];
  },

  renderHTML({ HTMLAttributes }) {
    const noteId = String(HTMLAttributes.noteId ?? "");
    const kind = HTMLAttributes.kind === "endnote" ? "endnote" : "footnote";
    const marker = String(HTMLAttributes.marker ?? "1");
    return [
      "sup",
      mergeAttributes({
        "data-docx-note-ref": noteId,
        "data-note-kind": kind,
        class: "vn-docx-note-ref",
      }),
      marker,
    ];
  },

  addCommands() {
    return {
      insertDocxNoteRef:
        (attrs) =>
        ({ commands }) =>
          commands.insertContent({
            type: this.name,
            attrs,
          }),
    };
  },
});

const SPECIAL_BULLET_CLASSES = new Set(["dash", "arrow", "check"]);

export const ListStyleAttributes = Extension.create({
  name: "listStyleAttributes",

  addGlobalAttributes() {
    return [
      {
        types: ["bulletList"],
        attributes: {
          listStyleType: {
            default: null,
            parseHTML: (el) =>
              el.getAttribute("data-list-style") ||
              el.style.listStyleType ||
              null,
            renderHTML: (attrs) => {
              const t = attrs.listStyleType as string | null;
              if (!t) return {};
              if (SPECIAL_BULLET_CLASSES.has(t)) {
                return {
                  "data-list-style": t,
                  class: `vn-list-${t}`,
                };
              }
              return {
                "data-list-style": t,
                style: `list-style-type: ${t}`,
              };
            },
          },
        },
      },
      {
        types: ["orderedList"],
        attributes: {
          listStyleType: {
            default: null,
            parseHTML: (el) =>
              el.getAttribute("data-list-style") ||
              el.style.listStyleType ||
              null,
            renderHTML: (attrs) => {
              const t = attrs.listStyleType as string | null;
              if (!t) return {};
              return {
                "data-list-style": t,
                style: `list-style-type: ${t}`,
              };
            },
          },
        },
      },
    ];
  },

  addCommands() {
    return {
      setBulletListStyle:
        (style: string) =>
        ({ editor, chain }) => {
          if (!editor.isActive("bulletList")) {
            return chain()
              .toggleBulletList()
              .updateAttributes("bulletList", { listStyleType: style })
              .run();
          }
          return chain()
            .updateAttributes("bulletList", { listStyleType: style })
            .run();
        },
      setOrderedListStyle:
        (style: string, start?: number) =>
        ({ editor, chain }) => {
          const attrs: Record<string, unknown> = { listStyleType: style };
          if (typeof start === "number" && start >= 1) attrs.start = start;
          if (!editor.isActive("orderedList")) {
            return chain()
              .toggleOrderedList()
              .updateAttributes("orderedList", attrs)
              .run();
          }
          return chain().updateAttributes("orderedList", attrs).run();
        },
      setOrderedListStart:
        (start: number) =>
        ({ chain }) =>
          chain()
            .updateAttributes("orderedList", { start: Math.max(1, start) })
            .run(),
    };
  },
});

// ---- Phase 2C Extensions: Track Changes & Comment Marks ----

export const TrackInsertion = Mark.create({
  name: "trackInsertion",
  inclusive: false,

  addAttributes() {
    return {
      author: {
        default: "Người dùng",
        parseHTML: (el) => el.getAttribute("data-author") || "Người dùng",
        renderHTML: (attrs) => ({ "data-author": String(attrs.author ?? "Người dùng") }),
      },
      date: {
        default: "",
        parseHTML: (el) => el.getAttribute("data-date") || "",
        renderHTML: (attrs) => (attrs.date ? { "data-date": String(attrs.date) } : {}),
      },
    };
  },

  parseHTML() {
    return [{ tag: "ins[data-track-ins]" }, { tag: "ins" }];
  },

  renderHTML({ HTMLAttributes }) {
    return [
      "ins",
      mergeAttributes(HTMLAttributes, {
        "data-track-ins": "true",
        class: "vn-track-ins",
      }),
      0,
    ];
  },
});

export const TrackDeletion = Mark.create({
  name: "trackDeletion",
  inclusive: false,

  addAttributes() {
    return {
      author: {
        default: "Người dùng",
        parseHTML: (el) => el.getAttribute("data-author") || "Người dùng",
        renderHTML: (attrs) => ({ "data-author": String(attrs.author ?? "Người dùng") }),
      },
      date: {
        default: "",
        parseHTML: (el) => el.getAttribute("data-date") || "",
        renderHTML: (attrs) => (attrs.date ? { "data-date": String(attrs.date) } : {}),
      },
    };
  },

  parseHTML() {
    return [{ tag: "del[data-track-del]" }];
  },

  renderHTML({ HTMLAttributes }) {
    return [
      "del",
      mergeAttributes(HTMLAttributes, {
        "data-track-del": "true",
        class: "vn-track-del",
      }),
      0,
    ];
  },
});

export const DocxCommentMark = Mark.create({
  name: "docxComment",
  inclusive: false,

  addAttributes() {
    return {
      commentId: {
        default: "",
        parseHTML: (el) => el.getAttribute("data-comment-id") || "",
        renderHTML: (attrs) =>
          attrs.commentId ? { "data-comment-id": String(attrs.commentId) } : {},
      },
    };
  },

  parseHTML() {
    return [{ tag: "span[data-comment-id]" }];
  },

  renderHTML({ HTMLAttributes }) {
    return [
      "span",
      mergeAttributes(HTMLAttributes, { class: "vn-docx-comment-hl" }),
      0,
    ];
  },

  addCommands() {
    return {
      setDocxCommentMark:
        (commentId: string) =>
        ({ commands }) =>
          commands.setMark(this.name, { commentId }),
      unsetDocxCommentMark:
        (commentId?: string) =>
        ({ state, dispatch }) => {
          const markType = state.schema.marks[this.name];
          if (!markType) return false;
          if (!commentId) {
            const { from, to } = state.selection;
            if (dispatch) dispatch(state.tr.removeMark(from, to, markType));
            return true;
          }
          const { tr, doc } = state;
          let changed = false;
          doc.descendants((node, pos) => {
            if (!node.isText) return;
            const hit = node.marks.find(
              (m) => m.type === markType && m.attrs.commentId === commentId
            );
            if (hit) {
              tr.removeMark(pos, pos + node.nodeSize, hit);
              changed = true;
            }
          });
          if (changed && dispatch) dispatch(tr);
          return changed;
        },
    };
  },
});

const trackChangesPluginKey = new PluginKey("vnTrackChanges");

export function createTrackChangesExtension(opts: {
  isEnabled: () => boolean;
  getAuthor: () => string;
}) {
  return Extension.create({
    name: "vnTrackChanges",
    addProseMirrorPlugins() {
      return [
        new Plugin({
          key: trackChangesPluginKey,
          props: {
            handleTextInput(view, from, to, text) {
              if (!opts.isEnabled() || view.composing || !text) return false;
              const { schema } = view.state;
              const insType = schema.marks.trackInsertion;
              const delType = schema.marks.trackDeletion;
              if (!insType || !delType) return false;

              const author = opts.getAuthor() || "Người dùng";
              const date = new Date().toISOString();
              const tr = view.state.tr;

              if (from < to) {
                let allIns = true;
                view.state.doc.nodesBetween(from, to, (node) => {
                  if (node.isText && !node.marks.some((m) => m.type === insType)) {
                    allIns = false;
                  }
                });
                if (allIns) {
                  tr.delete(from, to);
                  tr.insert(from, schema.text(text, [insType.create({ author, date })]));
                } else {
                  tr.addMark(from, to, delType.create({ author, date }));
                  tr.insert(to, schema.text(text, [insType.create({ author, date })]));
                }
              } else {
                tr.insert(from, schema.text(text, [insType.create({ author, date })]));
              }
              view.dispatch(tr.scrollIntoView());
              return true;
            },
            handleKeyDown(view, event) {
              if (!opts.isEnabled() || event.isComposing || view.composing) return false;
              if (event.key !== "Backspace" && event.key !== "Delete") return false;
              const { state } = view;
              const { schema, selection } = state;
              const insType = schema.marks.trackInsertion;
              const delType = schema.marks.trackDeletion;
              if (!insType || !delType) return false;

              let delFrom = selection.from;
              let delTo = selection.to;
              if (delFrom === delTo) {
                if (event.key === "Backspace") {
                  if (selection.$from.parentOffset === 0) return false;
                  delFrom = Math.max(selection.$from.start(), selection.from - 1);
                } else {
                  if (selection.$from.parentOffset >= selection.$from.parent.content.size) {
                    return false;
                  }
                  delTo = Math.min(selection.$from.end(), selection.to + 1);
                }
              }
              if (delFrom >= delTo) return false;

              let allIns = true;
              state.doc.nodesBetween(delFrom, delTo, (node) => {
                if (node.isText && !node.marks.some((m) => m.type === insType)) {
                  allIns = false;
                }
              });
              if (allIns) return false;

              const author = opts.getAuthor() || "Người dùng";
              const date = new Date().toISOString();
              const tr = state.tr.addMark(
                delFrom,
                delTo,
                delType.create({ author, date })
              );
              view.dispatch(
                tr.setSelection(state.selection.map(tr.doc, tr.mapping))
              );
              return true;
            },
          },
        }),
      ];
    },
  });
}

export const DocxMergeField = Node.create({
  name: "docxMergeField",
  inline: true,
  group: "inline",
  atom: true,
  selectable: true,

  addAttributes() {
    return {
      fieldName: { default: "" },
    };
  },

  parseHTML() {
    return [
      {
        tag: "span[data-merge-field]",
        getAttrs: (el) => ({
          fieldName: (el as HTMLElement).getAttribute("data-merge-field") || "",
        }),
      },
    ];
  },

  renderHTML({ HTMLAttributes }) {
    const fieldName = String(HTMLAttributes.fieldName ?? "");
    return [
      "span",
      mergeAttributes({
        "data-merge-field": fieldName,
        class: "vn-merge-field",
      }),
      `«${fieldName}»`,
    ];
  },

  addCommands() {
    return {
      insertMergeField:
        (fieldName: string) =>
        ({ commands }) =>
          commands.insertContent({
            type: this.name,
            attrs: { fieldName },
          }),
    };
  },
});

export function createDocxExtensions() {
  return [
    StarterKit.configure({
      heading: { levels: [1, 2, 3, 4] },
      link: false,
    }),
    TextStyle.configure({
      mergeNestedSpanStyles: true,
    }),
    FontSize,
    Color,
    TextHighlight,
    SuperscriptMark,
    SubscriptMark,
    DocxLink,
    DocxBookmark,
    DocxFootnoteRef,
    DocxEquation,
    DocxMergeField,
    TrackInsertion,
    TrackDeletion,
    DocxCommentMark,
    ListStyleAttributes,
    FontFamily,
    ParagraphFormatting,
    TextAlign.configure({
      types: ["heading", "paragraph"],
      alignments: ["left", "center", "right", "justify"],
    }),
    CustomTable.configure({
      resizable: true,
      cellMinWidth: 36,
    }),
    TableRow,
    CustomTableHeader,
    CustomTableCell,
    TabCharNode,
    TabStopLayoutExtension,
    TabHandler,
    CustomImage.configure({
      inline: false,
      allowBase64: true,
    }),
    PageBreak,
    DocxShape,
    Selection.configure({
      className: "selection",
    }),
    FindAndReplace.configure({
      searchDebounceMs: 120,
      injectCSS: false,
    }),
    InvisibleCharacters.configure({
      visible: false,
      injectCSS: false,
      builders: [
        new SpaceCharacter(),
        new HardBreakNode(),
        new ParagraphNode(),
        TabInvisibleNode,
      ],
    }),
    TableOfContents.configure({
      anchorTypes: ["heading"],
    }),
    Placeholder.configure({
      placeholder:
        "Bắt đầu soạn thảo văn bản hoặc chọn mẫu từ Kho mẫu của tôi...",
    }),
  ];
}
