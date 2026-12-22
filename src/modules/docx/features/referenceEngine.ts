import type { Editor } from "@tiptap/core";
import {
  CITATION_STYLES,
  bibliographyEntries,
  citationInstruction,
  formatCitation,
  type CitationStyleId,
  type SourceInfo,
} from "@/engines/docx-engine";

export {
  CITATION_STYLES,
  bibliographyEntries,
  citationInstruction,
  formatCitation,
  type CitationStyleId,
  type SourceInfo,
};

// ---- Escape helper for safe HTML insertion ----

export function escapeHtml(raw: string): string {
  return raw
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

// ---- Auto TOC ----

export type TocStyleId = "classic" | "formal" | "modern";

export interface TocHeadingItem {
  level: number;
  text: string;
  pos: number;
  pageApprox: number;
}

export const TOC_STYLES: Array<{
  id: TocStyleId;
  label: string;
  description: string;
}> = [
  { id: "classic", label: "Cổ điển", description: "Gọn, phân cấp bằng thụt lề" },
  { id: "formal", label: "Trang trọng", description: "Chấm nối & chữ đậm cho cấp 1" },
  { id: "modern", label: "Hiện đại", description: "Nhấn xanh dương tiêu đề chính" },
];

export function collectTocHeadings(
  editor: Editor,
  maxLevel = 3
): TocHeadingItem[] {
  const items: TocHeadingItem[] = [];
  let charAcc = 0;
  editor.state.doc.descendants((node, pos) => {
    if (node.isText && node.text) {
      charAcc += node.text.length;
    }
    if (node.type.name === "heading") {
      const level = Number(node.attrs.level) || 1;
      const text = node.textContent.trim();
      const upper = text.toUpperCase();
      if (
        text &&
        level <= maxLevel &&
        upper !== "MỤC LỤC" &&
        upper !== "TÀI LIỆU THAM KHẢO"
      ) {
        items.push({
          level,
          text,
          pos,
          pageApprox: Math.max(1, Math.floor(charAcc / 2200) + 1),
        });
      }
    }
  });
  return items;
}

export function buildAutoTocHtml(
  headings: TocHeadingItem[],
  opts: { title?: string; style: TocStyleId; showPageNumbers: boolean }
): string {
  const titleText = escapeHtml((opts.title ?? "MỤC LỤC").trim() || "MỤC LỤC");
  const titleColor = opts.style === "modern" ? "color: #1D4ED8; " : "";
  const headingHtml = `<h2 data-docx-toc-title="true" style="${titleColor}margin-bottom: 6pt">${titleText}</h2>`;

  const lines = headings.map((h) => {
    const indentPx = Math.max(0, h.level - 1) * 18;
    const safeText = escapeHtml(h.text);
    const isTop = h.level === 1;
    const color =
      opts.style === "modern" && isTop ? "color: #1E40AF; " : "";
    const content = isTop ? `<strong>${safeText}</strong>` : safeText;
    const pageSuffix = opts.showPageNumbers
      ? opts.style === "formal"
        ? ` <span style="color: #94A3B8">........</span> ${h.pageApprox}`
        : ` — ${h.pageApprox}`
      : "";
    return `<p data-toc-entry="true" style="${color}margin-left: ${indentPx}px; margin-bottom: 3pt">${content}${pageSuffix}</p>`;
  });

  return `${headingHtml}${lines.join("")}<p></p>`;
}

// ---- Footnotes & Endnotes ----

export type DocxNoteKind = "footnote" | "endnote";
export type NoteNumberFormat = "decimal" | "lower-alpha" | "lower-roman" | "symbol";

export interface DocxNoteItem {
  id: string;
  kind: DocxNoteKind;
  text: string;
}

function toRomanLower(num: number): string {
  const pairs: Array<[number, string]> = [
    [100, "c"],
    [90, "xc"],
    [50, "l"],
    [40, "xl"],
    [10, "x"],
    [9, "ix"],
    [5, "v"],
    [4, "iv"],
    [1, "i"],
  ];
  let n = Math.max(1, num);
  let out = "";
  for (const [val, sym] of pairs) {
    while (n >= val) {
      out += sym;
      n -= val;
    }
  }
  return out;
}

const NOTE_SYMBOLS = ["*", "†", "‡", "§", "‖", "¶"];

export function formatNoteMarker(
  index1Based: number,
  fmt: NoteNumberFormat
): string {
  const idx = Math.max(1, index1Based);
  switch (fmt) {
    case "lower-alpha": {
      const code = ((idx - 1) % 26) + 97;
      const repeat = Math.floor((idx - 1) / 26) + 1;
      return String.fromCharCode(code).repeat(repeat);
    }
    case "lower-roman":
      return toRomanLower(idx);
    case "symbol": {
      const sym = NOTE_SYMBOLS[(idx - 1) % NOTE_SYMBOLS.length];
      const repeat = Math.floor((idx - 1) / NOTE_SYMBOLS.length) + 1;
      return sym.repeat(repeat);
    }
    case "decimal":
    default:
      return String(idx);
  }
}

export const NOTE_FORMAT_OPTIONS: Array<{
  id: NoteNumberFormat;
  label: string;
}> = [
  { id: "decimal", label: "1, 2, 3, ..." },
  { id: "lower-alpha", label: "a, b, c, ..." },
  { id: "lower-roman", label: "i, ii, iii, ..." },
  { id: "symbol", label: "*, †, ‡, §" },
];

// ---- Bookmarks & Captions & Cross-References ----

export const CAPTION_LABELS = ["Hình", "Bảng", "Phương trình"] as const;
export type CaptionLabel = (typeof CAPTION_LABELS)[number];

export interface BookmarkRefItem {
  name: string;
  text: string;
  pos: number;
}

export interface CaptionRefItem {
  label: string;
  text: string;
  pos: number;
}

export function normalizeBookmarkName(raw: string): string {
  return raw
    .trim()
    .replace(/\s+/g, "_")
    .replace(/[^a-zA-Z0-9_\u00C0-\u024F\u1E00-\u1EFF]/g, "")
    .slice(0, 40);
}

export function collectBookmarks(editor: Editor): BookmarkRefItem[] {
  const seen = new Map<string, BookmarkRefItem>();
  editor.state.doc.descendants((node, pos) => {
    if (!node.isText) return;
    const bm = node.marks.find((m) => m.type.name === "docxBookmark");
    if (!bm) return;
    const name = String(bm.attrs.name || "").trim();
    if (!name) return;
    const prev = seen.get(name);
    if (prev) {
      prev.text += node.text ?? "";
    } else {
      seen.set(name, { name, text: node.text ?? "", pos });
    }
  });
  return [...seen.values()];
}

export function collectCaptions(editor: Editor): CaptionRefItem[] {
  const out: CaptionRefItem[] = [];
  const prefixRe = /^(Hình|Bảng|Phương trình)\s+\d+/i;
  editor.state.doc.descendants((node, pos) => {
    if (node.type.name !== "paragraph" && node.type.name !== "heading") return;
    const text = node.textContent.trim();
    if (!text) return;
    const attrLabel = node.attrs.captionLabel as string | null | undefined;
    if (attrLabel) {
      out.push({ label: attrLabel, text, pos });
      return;
    }
    const m = prefixRe.exec(text);
    if (m) {
      out.push({ label: m[1], text, pos });
    }
  });
  return out;
}

export function nextCaptionNumber(editor: Editor, label: string): number {
  const caps = collectCaptions(editor);
  const re = new RegExp(`^${label}\\s+(\\d+)`, "i");
  let max = 0;
  for (const c of caps) {
    if (c.label.toLowerCase() !== label.toLowerCase()) continue;
    const m = re.exec(c.text);
    if (m) max = Math.max(max, Number(m[1]) || 0);
    else max = Math.max(max, 1);
  }
  return max + 1;
}

export function formatCaptionHtml(
  label: string,
  num: number,
  title: string,
  separator: ":" | "." | "—" = ":"
): string {
  const safeLabel = escapeHtml(label);
  const safeTitle = escapeHtml(title.trim());
  const suffix = safeTitle ? `${separator} ${safeTitle}` : "";
  return `<p data-caption-label="${safeLabel}" style="text-align: center; font-style: italic; margin-top: 4pt; margin-bottom: 6pt"><strong>${safeLabel} ${num}</strong>${suffix}</p>`;
}

// ---- Citations & Bibliography ----

export function buildCitationInlineHtml(
  source: SourceInfo,
  allSources: SourceInfo[],
  style: CitationStyleId
): string {
  const instr = citationInstruction(source.tag);
  const formatted =
    formatCitation(
      instr,
      allSources,
      style,
      allSources.map((s) => s.tag)
    ) ?? `(${source.tag})`;
  return `<span data-docx-citation="${escapeHtml(source.tag)}">${escapeHtml(formatted)}</span>`;
}

export function buildBibliographyHtml(
  sources: SourceInfo[],
  style: CitationStyleId
): string {
  const entries = bibliographyEntries(
    sources,
    style,
    sources.map((s) => s.tag)
  );
  const lines = entries.map((segs) => {
    const inner = segs
      .map((seg) =>
        seg.italic ? `<em>${escapeHtml(seg.text)}</em>` : escapeHtml(seg.text)
      )
      .join("");
    return `<p style="margin-left: 24pt; text-indent: -24pt; margin-bottom: 4pt">${inner}</p>`;
  });
  return `<h2 data-docx-bib-title="true" style="margin-bottom: 6pt">TÀI LIỆU THAM KHẢO</h2>${lines.join("")}<p></p>`;
}

// ---- Bullets, Numbering & Multilevel Presets ----

export const BULLET_STYLE_PRESETS: Array<{
  id: string;
  label: string;
  glyph: string;
  cssType: string;
}> = [
  { id: "disc", label: "Chấm tròn đặc", glyph: "•", cssType: "disc" },
  { id: "circle", label: "Chấm tròn rỗng", glyph: "◦", cssType: "circle" },
  { id: "square", label: "Ô vuông", glyph: "▪", cssType: "square" },
  { id: "dash", label: "Gạch ngang", glyph: "–", cssType: "dash" },
  { id: "arrow", label: "Mũi tên", glyph: "→", cssType: "arrow" },
  { id: "check", label: "Dấu tích", glyph: "✓", cssType: "check" },
];

export const ORDERED_STYLE_PRESETS: Array<{
  id: string;
  label: string;
  sample: string;
  cssType: string;
}> = [
  { id: "decimal", label: "Số Ả Rập", sample: "1. 2. 3.", cssType: "decimal" },
  { id: "lower-alpha", label: "Chữ thường", sample: "a. b. c.", cssType: "lower-alpha" },
  { id: "upper-alpha", label: "Chữ hoa", sample: "A. B. C.", cssType: "upper-alpha" },
  { id: "upper-roman", label: "La Mã hoa", sample: "I. II. III.", cssType: "upper-roman" },
  { id: "lower-roman", label: "La Mã thường", sample: "i. ii. iii.", cssType: "lower-roman" },
];

export const MULTILEVEL_PRESETS: Array<{
  id: string;
  label: string;
  preview: string[];
  rootType: "ordered";
  rootStyle: string;
}> = [
  {
    id: "tech",
    label: "Kỹ thuật",
    preview: ["1. Mục chính", "1.1. Mục con", "1.1.1. Chi tiết"],
    rootType: "ordered",
    rootStyle: "decimal",
  },
  {
    id: "doc",
    label: "Văn bản",
    preview: ["I. Phần lớn", "1. Mục nhỏ", "a) Ý chi tiết"],
    rootType: "ordered",
    rootStyle: "upper-roman",
  },
  {
    id: "report",
    label: "Báo cáo",
    preview: ["A. Nội dung", "I. Kết quả", "1. Chi tiết"],
    rootType: "ordered",
    rootStyle: "upper-alpha",
  },
];
