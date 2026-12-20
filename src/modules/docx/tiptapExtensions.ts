import { Extension, Mark, Node, mergeAttributes } from "@tiptap/core";
import Color from "@tiptap/extension-color";
import FontFamily from "@tiptap/extension-font-family";
import Image from "@tiptap/extension-image";
import Placeholder from "@tiptap/extension-placeholder";
import Table from "@tiptap/extension-table";
import TableCell from "@tiptap/extension-table-cell";
import TableHeader from "@tiptap/extension-table-header";
import TableRow from "@tiptap/extension-table-row";
import TextAlign from "@tiptap/extension-text-align";
import TextStyle from "@tiptap/extension-text-style";
import Underline from "@tiptap/extension-underline";
import { ReactNodeViewRenderer } from "@tiptap/react";
import StarterKit from "@tiptap/starter-kit";
import {
  DEFAULT_SHAPE_ATTRS,
  ShapeNodeView,
  type DocxShapeAttrs,
  type DocxShapeType,
} from "@/modules/docx/ShapeNodeView";
import type {
  CellBorderPreset,
  CellSideBorders,
  TabLeader,
  TabStopDef,
} from "@/modules/docx/types";

export type TextCaseTransform = "upper" | "lower" | "title" | "sentence";

declare module "@tiptap/core" {
  interface Commands<ReturnType> {
    fontSize: {
      setFontSize: (size: string) => ReturnType;
      unsetFontSize: () => ReturnType;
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
      insertTabStopChar: (opts?: { leader?: TabLeader; posCm?: number }) => ReturnType;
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
        cellPaddingPx?: number | null;
        repeatHeaderRow?: boolean;
      }) => ReturnType;
      equalizeColumnWidths: () => ReturnType;
      setCellVerticalAlign: (align: "top" | "middle" | "bottom") => ReturnType;
      setCellBackground: (color: string | null) => ReturnType;
      applyTableBorderPreset: (
        preset: CellBorderPreset,
        color?: string,
        widthPx?: number
      ) => ReturnType;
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
    };
  },

  parseHTML() {
    return [{ tag: 'span[data-tab-stop="true"]' }];
  },

  renderHTML({ HTMLAttributes }) {
    const leader = (HTMLAttributes["data-leader"] as TabLeader) || "none";
    const widthStyle = HTMLAttributes["data-pos-cm"]
      ? `min-width: ${Math.max(0.8, Math.min(8, Number(HTMLAttributes["data-pos-cm"]) * 0.48)).toFixed(2)}cm`
      : "min-width: 1.27cm";
    return [
      "span",
      mergeAttributes(HTMLAttributes, {
        "data-tab-stop": "true",
        class: `vn-tab-stop vn-tab-leader-${leader}`,
        style: widthStyle,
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
            },
          }),
    };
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
            parseHTML: (el) => el.style.marginTop || null,
            renderHTML: (attrs) =>
              attrs.spaceBefore ? { style: `margin-top: ${attrs.spaceBefore}` } : {},
          },
          spaceAfter: {
            default: null,
            parseHTML: (el) => el.style.marginBottom || null,
            renderHTML: (attrs) =>
              attrs.spaceAfter ? { style: `margin-bottom: ${attrs.spaceAfter}` } : {},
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
        ({ commands }) => {
          const base = DEFAULT_SHAPE_ATTRS[shapeType];
          return commands.insertContent({
            type: this.name,
            attrs: { ...base, ...overrides },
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
        renderHTML: (attrs) =>
          attrs.widthPx
            ? {
                "data-width-px": String(attrs.widthPx),
                style: `width: ${attrs.widthPx}px`,
              }
            : {},
      },
      align: {
        default: "left",
        parseHTML: (el) => el.getAttribute("data-align") || "left",
        renderHTML: (attrs) => {
          const align = (attrs.align as string) || "left";
          const margin =
            align === "center"
              ? "display: block; margin-left: auto; margin-right: auto"
              : align === "right"
                ? "display: block; margin-left: auto; margin-right: 0"
                : "display: inline-block";
          return { "data-align": align, style: margin };
        },
      },
      caption: {
        default: "",
        parseHTML: (el) => el.getAttribute("data-caption") || "",
        renderHTML: (attrs) =>
          attrs.caption ? { "data-caption": attrs.caption } : {},
      },
    };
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
        renderHTML: (attrs) => {
          const w = Number(attrs.tableWidthPct) || 100;
          return {
            "data-table-width": String(w),
            style: w !== 100 ? `width: ${w}%` : undefined,
          };
        },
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
    };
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
          const pos = findActiveTablePos(state);
          if (pos === null) return false;
          const node = state.doc.nodeAt(pos);
          if (!node) return false;
          if (dispatch) {
            dispatch(
              state.tr.setNodeMarkup(pos, undefined, {
                ...node.attrs,
                ...opts,
              })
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

export function createDocxExtensions() {
  return [
    StarterKit.configure({
      heading: { levels: [1, 2, 3, 4] },
    }),
    Underline,
    TextStyle,
    FontSize,
    Color,
    TextHighlight,
    SuperscriptMark,
    SubscriptMark,
    DocxLink,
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
    TabHandler,
    CustomImage.configure({
      inline: false,
      allowBase64: true,
    }),
    PageBreak,
    DocxShape,
    Placeholder.configure({
      placeholder:
        "Bắt đầu soạn thảo văn bản hoặc chọn tab 'Mẫu NĐ30' để điền nhanh biểu mẫu hành chính...",
    }),
  ];
}
