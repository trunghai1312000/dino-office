import JSZip from "jszip";
import type {
  DocxDocumentConfig,
  PageMarginsMm,
  TabLeader,
  TabStopAlign,
  TabStopDef,
} from "@/modules/docx/types";

/* -------------------------------------------------------------------------- */
/* Minimal pure-TS XML parser (works identically in WebView2 and Node Vitest) */
/* -------------------------------------------------------------------------- */

interface XmlNode {
  tag: string;
  attrs: Record<string, string>;
  children: XmlNode[];
  text?: string;
}

function decodeXmlEntities(input: string): string {
  return input
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#(\d+);/g, (_, code) => String.fromCharCode(Number(code)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex) =>
      String.fromCharCode(parseInt(hex, 16))
    )
    .replace(/&amp;/g, "&");
}

function escapeHtml(text: string): string {
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function parseXmlAttrs(raw: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  const regex =
    /([a-zA-Z_:][-a-zA-Z0-9_:.]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let match: RegExpExecArray | null;
  while ((match = regex.exec(raw)) !== null) {
    attrs[match[1]] = decodeXmlEntities(match[2] ?? match[3] ?? "");
  }
  return attrs;
}

function parseXml(xml: string): XmlNode {
  const root: XmlNode = { tag: "#root", attrs: {}, children: [] };
  const stack: XmlNode[] = [root];
  const tokenRegex =
    /<\?[\s\S]*?\?>|<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\/?[^>]+>|[^<]+/g;
  let match: RegExpExecArray | null;

  while ((match = tokenRegex.exec(xml)) !== null) {
    const token = match[0];
    if (token.startsWith("<?") || token.startsWith("<!--")) continue;

    if (token.startsWith("<![CDATA[")) {
      const cdata = token.slice(9, -3);
      if (cdata) {
        stack[stack.length - 1].children.push({
          tag: "#text",
          attrs: {},
          children: [],
          text: cdata,
        });
      }
      continue;
    }

    if (token.startsWith("</")) {
      const closeName = token.slice(2, -1).trim();
      for (let i = stack.length - 1; i >= 1; i--) {
        if (stack[i].tag === closeName) {
          stack.length = i;
          break;
        }
      }
      continue;
    }

    if (token.startsWith("<")) {
      const selfClosing = token.endsWith("/>");
      const inner = token.slice(1, selfClosing ? -2 : -1).trim();
      const firstSpace = inner.search(/\s/);
      const tag = firstSpace === -1 ? inner : inner.slice(0, firstSpace);
      const rawAttrs = firstSpace === -1 ? "" : inner.slice(firstSpace + 1);
      const node: XmlNode = {
        tag,
        attrs: parseXmlAttrs(rawAttrs),
        children: [],
      };
      stack[stack.length - 1].children.push(node);
      if (!selfClosing) {
        stack.push(node);
      }
      continue;
    }

    const text = decodeXmlEntities(token);
    if (text) {
      stack[stack.length - 1].children.push({
        tag: "#text",
        attrs: {},
        children: [],
        text,
      });
    }
  }

  return root;
}

function getChild(node: XmlNode | undefined, tag: string): XmlNode | undefined {
  return node?.children.find((c) => c.tag === tag);
}

function getChildren(node: XmlNode | undefined, tag: string): XmlNode[] {
  return node ? node.children.filter((c) => c.tag === tag) : [];
}

function findFirstDescendant(node: XmlNode, tag: string): XmlNode | undefined {
  for (const child of node.children) {
    if (child.tag === tag) return child;
    const found = findFirstDescendant(child, tag);
    if (found) return found;
  }
  return undefined;
}

function findAllDescendants(node: XmlNode, tag: string, out: XmlNode[] = []): XmlNode[] {
  for (const child of node.children) {
    if (child.tag === tag) out.push(child);
    findAllDescendants(child, tag, out);
  }
  return out;
}

function collectNodeText(node: XmlNode): string {
  if (node.tag === "#text") return node.text ?? "";
  let res = "";
  for (const child of node.children) res += collectNodeText(child);
  return res;
}

function twipToMm(twip: number): number {
  return Math.round((twip / 1440) * 25.4);
}

function twipToPt(twip: number): number {
  return Math.round((twip / 20) * 10) / 10;
}

function isToggleEnabled(el: XmlNode | undefined): boolean | undefined {
  if (!el) return undefined;
  const val = el.attrs["w:val"];
  if (val === undefined) return true;
  const lower = val.toLowerCase();
  return lower !== "0" && lower !== "false" && lower !== "none" && lower !== "off";
}

function isBorderVisible(el: XmlNode | undefined): boolean {
  if (!el) return false;
  const val = (el.attrs["w:val"] ?? "").toLowerCase();
  if (!val || val === "none" || val === "nil") return false;
  const sz = Number(el.attrs["w:sz"] ?? "4");
  if (Number.isFinite(sz) && sz === 0) return false;
  return true;
}

/* -------------------------------------------------------------------------- */
/* Style, numbering & media relationship extraction                           */
/* -------------------------------------------------------------------------- */

interface RunStyle {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  highlightColor?: string;
  vertAlign?: "superscript" | "subscript";
  fontSizePt?: number;
  fontFamily?: string;
}

interface ParagraphStyle {
  align?: "left" | "center" | "right" | "justify";
  firstLineIndentPt?: number;
  hangingIndentPt?: number;
  leftIndentPt?: number;
  rightIndentPt?: number;
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  lineHeight?: string;
  hasBottomBorder?: boolean;
  tabStops?: TabStopDef[];
  headingLevel?: 1 | 2 | 3 | 4;
}

interface StyleEntry {
  styleId: string;
  name?: string;
  type: string;
  basedOn?: string;
  rPr: RunStyle;
  pPr: ParagraphStyle;
  hasVisibleTableBorders?: boolean;
  hasExplicitTableBorders?: boolean;
}

function extractRunStyle(rPr: XmlNode | undefined): RunStyle {
  const style: RunStyle = {};
  if (!rPr) return style;

  const bold = isToggleEnabled(getChild(rPr, "w:b"));
  if (bold !== undefined) style.bold = bold;

  const italic = isToggleEnabled(getChild(rPr, "w:i"));
  if (italic !== undefined) style.italic = italic;

  const uEl = getChild(rPr, "w:u");
  if (uEl) {
    const val = (uEl.attrs["w:val"] ?? "single").toLowerCase();
    style.underline = val !== "none" && val !== "false" && val !== "0";
  }

  const strike = isToggleEnabled(getChild(rPr, "w:strike"));
  if (strike !== undefined) style.strike = strike;

  const colorVal = getChild(rPr, "w:color")?.attrs["w:val"];
  if (colorVal && /^[0-9a-fA-F]{6}$/.test(colorVal)) {
    style.color = `#${colorVal.toUpperCase()}`;
  }

  const hlVal = getChild(rPr, "w:highlight")?.attrs["w:val"]?.toLowerCase();
  if (hlVal && hlVal !== "none") {
    const HL_MAP: Record<string, string> = {
      yellow: "#FEF08A",
      green: "#BBF7D0",
      cyan: "#A5F3FC",
      magenta: "#FBCFE8",
      blue: "#BFDBFE",
      red: "#FECACA",
      lightgray: "#E2E8F0",
      lightGray: "#E2E8F0",
      darkgray: "#CBD5E1",
      darkYellow: "#FDE68A",
    };
    style.highlightColor = HL_MAP[hlVal] ?? "#FEF08A";
  }

  const rShd = getChild(rPr, "w:shd")?.attrs["w:fill"];
  if (
    !style.highlightColor &&
    rShd &&
    /^[0-9a-fA-F]{6}$/.test(rShd) &&
    rShd.toUpperCase() !== "FFFFFF"
  ) {
    style.highlightColor = `#${rShd.toUpperCase()}`;
  }

  const vertVal = getChild(rPr, "w:vertAlign")?.attrs["w:val"]?.toLowerCase();
  if (vertVal === "superscript" || vertVal === "subscript") {
    style.vertAlign = vertVal;
  }

  const szVal = getChild(rPr, "w:sz")?.attrs["w:val"];
  if (szVal) {
    const halfPt = Number(szVal);
    if (Number.isFinite(halfPt) && halfPt > 0) {
      style.fontSizePt = halfPt / 2;
    }
  }

  const rFonts = getChild(rPr, "w:rFonts");
  if (rFonts) {
    const font =
      rFonts.attrs["w:ascii"] ||
      rFonts.attrs["w:hAnsi"] ||
      rFonts.attrs["w:cs"];
    if (font) style.fontFamily = font;
  }

  return style;
}

function mapJcToAlign(
  jcVal?: string
): "left" | "center" | "right" | "justify" | undefined {
  if (!jcVal) return undefined;
  switch (jcVal.toLowerCase()) {
    case "center":
      return "center";
    case "right":
    case "end":
      return "right";
    case "both":
    case "distribute":
    case "thaiDistribute":
      return "justify";
    case "left":
    case "start":
      return "left";
    default:
      return undefined;
  }
}

function extractParagraphStyle(pPr: XmlNode | undefined): ParagraphStyle {
  const style: ParagraphStyle = {};
  if (!pPr) return style;

  const jc = getChild(pPr, "w:jc")?.attrs["w:val"];
  const align = mapJcToAlign(jc);
  if (align) style.align = align;

  const ind = getChild(pPr, "w:ind");
  if (ind) {
    const firstLine = Number(ind.attrs["w:firstLine"]);
    if (Number.isFinite(firstLine) && firstLine > 0) {
      style.firstLineIndentPt = twipToPt(firstLine);
    }
    const hanging = Number(ind.attrs["w:hanging"]);
    if (Number.isFinite(hanging) && hanging > 0) {
      style.hangingIndentPt = twipToPt(hanging);
    }
    const left = Number(ind.attrs["w:left"] ?? ind.attrs["w:start"]);
    if (Number.isFinite(left) && left > 0) {
      style.leftIndentPt = twipToPt(left);
    }
    const right = Number(ind.attrs["w:right"] ?? ind.attrs["w:end"]);
    if (Number.isFinite(right) && right > 0) {
      style.rightIndentPt = twipToPt(right);
    }
  }

  const tabsNode = getChild(pPr, "w:tabs");
  if (tabsNode) {
    const stops: TabStopDef[] = [];
    for (const tabEl of getChildren(tabsNode, "w:tab")) {
      const val = (tabEl.attrs["w:val"] ?? "left").toLowerCase();
      if (val === "clear") continue;
      const posTwip = Number(tabEl.attrs["w:pos"]);
      if (!Number.isFinite(posTwip) || posTwip <= 0) continue;
      const align: TabStopAlign =
        val === "center" ? "center" : val === "right" ? "right" : "left";
      const leaderRaw = (tabEl.attrs["w:leader"] ?? "none").toLowerCase();
      const leader: TabLeader =
        leaderRaw === "dot"
          ? "dot"
          : leaderRaw === "underscore"
            ? "underscore"
            : leaderRaw === "hyphen" || leaderRaw === "middledot"
              ? "dash"
              : "none";
      stops.push({
        posCm: Math.round(((posTwip / 1440) * 2.54) * 100) / 100,
        align,
        leader,
      });
    }
    if (stops.length > 0) style.tabStops = stops;
  }

  const spacing = getChild(pPr, "w:spacing");
  if (spacing) {
    const beforeTwip = Number(spacing.attrs["w:before"]);
    if (Number.isFinite(beforeTwip) && beforeTwip > 0) {
      style.spaceBeforePt = twipToPt(beforeTwip);
    }
    const afterTwip = Number(spacing.attrs["w:after"]);
    if (Number.isFinite(afterTwip) && afterTwip > 0) {
      style.spaceAfterPt = twipToPt(afterTwip);
    }
    const lineVal = Number(spacing.attrs["w:line"]);
    const rule = (spacing.attrs["w:lineRule"] ?? "auto").toLowerCase();
    if (rule === "auto" && Number.isFinite(lineVal) && lineVal >= 200) {
      const ratio = Math.max(1.0, Math.min(2.5, Math.round((lineVal / 240) * 20) / 20));
      if (Math.abs(ratio - 1.5) > 0.05) {
        style.lineHeight = ratio.toFixed(2).replace(/\.00$/, ".0");
      }
    }
  }

  const pBdrBottom = getChild(getChild(pPr, "w:pBdr"), "w:bottom");
  if (isBorderVisible(pBdrBottom)) {
    style.hasBottomBorder = true;
  }

  const outlineVal = getChild(pPr, "w:outlineLvl")?.attrs["w:val"];
  if (outlineVal !== undefined) {
    const lvl = Number(outlineVal);
    if (lvl >= 0 && lvl <= 3) {
      style.headingLevel = (lvl + 1) as 1 | 2 | 3 | 4;
    }
  }

  return style;
}

function inspectTableBorders(bordersNode: XmlNode | undefined): {
  explicit: boolean;
  visible: boolean;
} {
  if (!bordersNode) return { explicit: false, visible: false };
  const sides = [
    "w:top",
    "w:bottom",
    "w:left",
    "w:right",
    "w:insideH",
    "w:insideV",
    "w:start",
    "w:end",
  ];
  let explicit = false;
  let visible = false;
  for (const side of sides) {
    const el = getChild(bordersNode, side);
    if (!el) continue;
    explicit = true;
    if (isBorderVisible(el)) visible = true;
  }
  return { explicit, visible };
}

interface ParsedStyles {
  defaultRun: RunStyle;
  defaultParagraph: ParagraphStyle;
  styles: Map<string, StyleEntry>;
}

function parseStylesXml(xml?: string): ParsedStyles {
  const result: ParsedStyles = {
    defaultRun: {},
    defaultParagraph: {},
    styles: new Map(),
  };
  if (!xml) return result;

  const doc = parseXml(xml);
  const stylesRoot = getChild(doc, "w:styles");
  if (!stylesRoot) return result;

  const defaults = getChild(stylesRoot, "w:docDefaults");
  if (defaults) {
    const rPrDef = getChild(getChild(defaults, "w:rPrDefault"), "w:rPr");
    const pPrDef = getChild(getChild(defaults, "w:pPrDefault"), "w:pPr");
    result.defaultRun = extractRunStyle(rPrDef);
    result.defaultParagraph = extractParagraphStyle(pPrDef);
  }

  for (const sNode of getChildren(stylesRoot, "w:style")) {
    const styleId = sNode.attrs["w:styleId"];
    if (!styleId) continue;

    const tblBorders = getChild(getChild(sNode, "w:tblPr"), "w:tblBorders");
    const borderInfo = inspectTableBorders(tblBorders);

    const entry: StyleEntry = {
      styleId,
      name: getChild(sNode, "w:name")?.attrs["w:val"],
      type: sNode.attrs["w:type"] ?? "paragraph",
      basedOn: getChild(sNode, "w:basedOn")?.attrs["w:val"],
      rPr: extractRunStyle(getChild(sNode, "w:rPr")),
      pPr: extractParagraphStyle(getChild(sNode, "w:pPr")),
      hasExplicitTableBorders: borderInfo.explicit,
      hasVisibleTableBorders: borderInfo.visible,
    };
    result.styles.set(styleId, entry);
  }

  return result;
}

function resolveStyleChain(
  parsed: ParsedStyles,
  styleId?: string
): { run: RunStyle; para: ParagraphStyle; name?: string } {
  const run: RunStyle = { ...parsed.defaultRun };
  const para: ParagraphStyle = { ...parsed.defaultParagraph };
  if (!styleId) return { run, para };

  const chain: StyleEntry[] = [];
  const visited = new Set<string>();
  let curr: string | undefined = styleId;
  while (curr && !visited.has(curr)) {
    visited.add(curr);
    const entry = parsed.styles.get(curr);
    if (!entry) break;
    chain.unshift(entry);
    curr = entry.basedOn;
  }

  for (const item of chain) {
    Object.assign(run, item.rPr);
    Object.assign(para, item.pPr);
  }

  return {
    run,
    para,
    name: parsed.styles.get(styleId)?.name,
  };
}

function resolveTableStyleBorders(
  parsed: ParsedStyles,
  styleId?: string
): { explicit: boolean; visible: boolean } {
  if (!styleId) return { explicit: false, visible: false };
  const visited = new Set<string>();
  let curr: string | undefined = styleId;
  while (curr && !visited.has(curr)) {
    visited.add(curr);
    const entry = parsed.styles.get(curr);
    if (!entry) break;
    if (entry.hasExplicitTableBorders) {
      return {
        explicit: true,
        visible: Boolean(entry.hasVisibleTableBorders),
      };
    }
    curr = entry.basedOn;
  }
  return { explicit: false, visible: false };
}

function parseNumberingXml(xml?: string): Map<string, "ul" | "ol"> {
  const numIdToTag = new Map<string, "ul" | "ol">();
  if (!xml) return numIdToTag;

  const doc = parseXml(xml);
  const root = getChild(doc, "w:numbering");
  if (!root) return numIdToTag;

  const abstractFmt = new Map<string, "ul" | "ol">();
  for (const abs of getChildren(root, "w:abstractNum")) {
    const absId = abs.attrs["w:abstractNumId"];
    if (!absId) continue;
    const lvl0 =
      getChildren(abs, "w:lvl").find((l) => l.attrs["w:ilvl"] === "0") ??
      getChild(abs, "w:lvl");
    const numFmt = (
      getChild(lvl0, "w:numFmt")?.attrs["w:val"] ?? "bullet"
    ).toLowerCase();
    abstractFmt.set(absId, numFmt === "bullet" ? "ul" : "ol");
  }

  for (const num of getChildren(root, "w:num")) {
    const numId = num.attrs["w:numId"];
    const absId = getChild(num, "w:abstractNumId")?.attrs["w:val"];
    if (numId && absId) {
      numIdToTag.set(numId, abstractFmt.get(absId) ?? "ul");
    }
  }

  return numIdToTag;
}

function parseRelsXml(xml?: string): Map<string, string> {
  const map = new Map<string, string>();
  if (!xml) return map;
  const doc = parseXml(xml);
  const rels = getChild(doc, "Relationships");
  if (!rels) return map;

  for (const rel of getChildren(rels, "Relationship")) {
    const id = rel.attrs["Id"];
    const target = rel.attrs["Target"];
    if (id && target) {
      map.set(id, target);
    }
  }
  return map;
}

function mimeFromPath(path: string): string | null {
  const lower = path.toLowerCase();
  if (lower.endsWith(".png")) return "image/png";
  if (lower.endsWith(".jpg") || lower.endsWith(".jpeg")) return "image/jpeg";
  if (lower.endsWith(".gif")) return "image/gif";
  if (lower.endsWith(".webp")) return "image/webp";
  if (lower.endsWith(".bmp")) return "image/bmp";
  return null;
}

function detectHeadingLevel(
  styleId?: string,
  styleName?: string,
  para?: ParagraphStyle
): 1 | 2 | 3 | 4 | undefined {
  if (para?.headingLevel) return para.headingLevel;
  const combined = `${styleId ?? ""} ${styleName ?? ""}`.toLowerCase();
  const match = combined.match(/heading\s*([1-4])/);
  if (match) return Number(match[1]) as 1 | 2 | 3 | 4;
  return undefined;
}

/* -------------------------------------------------------------------------- */
/* OOXML Element → HTML conversion                                            */
/* -------------------------------------------------------------------------- */

interface ImportContext {
  styles: ParsedStyles;
  numbering: Map<string, "ul" | "ol">;
  mediaDataUrls: Map<string, string>;
}

function renderRunHtml(
  rNode: XmlNode,
  baseStyle: RunStyle,
  ctx: ImportContext,
  paraTabStops?: TabStopDef[]
): string {
  const rPr = getChild(rNode, "w:rPr");
  const rStyleId = getChild(rPr, "w:rStyle")?.attrs["w:val"];
  const charResolved = resolveStyleChain(ctx.styles, rStyleId);
  const direct = extractRunStyle(rPr);

  const merged: RunStyle = {
    ...baseStyle,
    ...charResolved.run,
    ...direct,
  };

  let inner = "";

  const defaultLeader = paraTabStops?.[0]?.leader ?? "none";
  const defaultPosAttr = paraTabStops?.[0]?.posCm
    ? ` data-pos-cm="${paraTabStops[0].posCm}"`
    : "";
  const makeTabSpan = () =>
    `<span data-tab-stop="true" data-leader="${defaultLeader}"${defaultPosAttr} class="vn-tab-stop vn-tab-leader-${defaultLeader}" style="min-width: 1.27cm">\t</span>`;

  for (const child of rNode.children) {
    if (child.tag === "w:t") {
      const rawText = collectNodeText(child);
      if (rawText.includes("\t")) {
        inner += rawText.split("\t").map(escapeHtml).join(makeTabSpan());
      } else {
        inner += escapeHtml(rawText);
      }
    } else if (child.tag === "w:br") {
      inner += "<br>";
    } else if (child.tag === "w:tab") {
      inner += makeTabSpan();
    } else if (child.tag === "w:drawing" || child.tag === "w:pict") {
      const blip = findFirstDescendant(child, "a:blip");
      const vImg = findFirstDescendant(child, "v:imagedata");
      const rId = blip?.attrs["r:embed"] ?? vImg?.attrs["r:id"];
      if (rId && ctx.mediaDataUrls.has(rId)) {
        inner += `<img src="${ctx.mediaDataUrls.get(rId)}" alt="Ảnh trong tài liệu" />`;
      } else {
        // Detect Word divider line shapes (<v:line> or DrawingML preset line)
        const vLine = findFirstDescendant(child, "v:line");
        const prstGeom = findFirstDescendant(child, "a:prstGeom");
        if (vLine || prstGeom?.attrs["prst"] === "line") {
          inner += `<div data-docx-shape="true" data-shape-type="line-short" data-width="140" data-height="12" data-fill="transparent" data-stroke="#0F172A" data-stroke-width="1" data-align="center" data-label=""></div>`;
        }
      }
    }
  }

  if (!inner) return "";

  const isOnlyImage = inner.startsWith("<img ") && !inner.includes("<br>");
  if (isOnlyImage) return inner;

  const spanStyles: string[] = [];
  if (merged.fontSizePt && Math.abs(merged.fontSizePt - 13) > 0.1) {
    spanStyles.push(`font-size: ${merged.fontSizePt}pt`);
  }
  if (merged.color && merged.color !== "#000000" && merged.color !== "#0F172A") {
    spanStyles.push(`color: ${merged.color}`);
  }
  if (
    merged.fontFamily &&
    merged.fontFamily.toLowerCase() !== "times new roman"
  ) {
    spanStyles.push(`font-family: ${escapeHtml(merged.fontFamily)}`);
  }

  let html = inner;
  if (spanStyles.length > 0) {
    html = `<span style="${spanStyles.join("; ")}">${html}</span>`;
  }
  if (merged.strike) html = `<s>${html}</s>`;
  if (merged.underline) html = `<u>${html}</u>`;
  if (merged.italic) html = `<em>${html}</em>`;
  if (merged.bold) html = `<strong>${html}</strong>`;
  if (merged.highlightColor) {
    html = `<mark style="background-color: ${merged.highlightColor}">${html}</mark>`;
  }
  if (merged.vertAlign === "superscript") html = `<sup>${html}</sup>`;
  if (merged.vertAlign === "subscript") html = `<sub>${html}</sub>`;

  return html;
}

function renderParagraphHtml(
  pNode: XmlNode,
  ctx: ImportContext,
  overrideDefaultRun?: RunStyle,
  inTableCell = false
): { html: string; listTag?: "ul" | "ol"; numId?: string } {
  const pPr = getChild(pNode, "w:pPr");
  const pStyleId = getChild(pPr, "w:pStyle")?.attrs["w:val"];
  const resolved = resolveStyleChain(ctx.styles, pStyleId);
  const directPara = extractParagraphStyle(pPr);

  const paraStyle: ParagraphStyle = {
    ...resolved.para,
    ...directPara,
  };

  const baseRun: RunStyle = {
    ...resolved.run,
    ...overrideDefaultRun,
  };

  const numPr = getChild(pPr, "w:numPr");
  const numId = getChild(numPr, "w:numId")?.attrs["w:val"];
  const listTag = numId ? ctx.numbering.get(numId) : undefined;

  let content = "";
  for (const child of pNode.children) {
    if (child.tag === "w:r") {
      content += renderRunHtml(child, baseRun, ctx, paraStyle.tabStops);
    } else if (child.tag === "w:hyperlink") {
      for (const hChild of getChildren(child, "w:r")) {
        content += renderRunHtml(hChild, baseRun, ctx, paraStyle.tabStops);
      }
    } else if (child.tag === "w:smartTag" || child.tag === "w:sdt") {
      const sdtContent = getChild(child, "w:sdtContent") ?? child;
      for (const rNode of findAllDescendants(sdtContent, "w:r")) {
        content += renderRunHtml(rNode, baseRun, ctx, paraStyle.tabStops);
      }
    }
  }

  if (!content.trim()) {
    content = "<br>";
  }

  const pStyles: string[] = [];
  if (paraStyle.align) pStyles.push(`text-align: ${paraStyle.align}`);
  if (paraStyle.firstLineIndentPt && paraStyle.firstLineIndentPt >= 4) {
    pStyles.push(`text-indent: ${paraStyle.firstLineIndentPt}pt`);
  } else if (paraStyle.hangingIndentPt && paraStyle.hangingIndentPt >= 4) {
    pStyles.push(`text-indent: -${paraStyle.hangingIndentPt}pt`);
  }
  if (!listTag && paraStyle.leftIndentPt && paraStyle.leftIndentPt >= 4) {
    pStyles.push(`margin-left: ${paraStyle.leftIndentPt}pt`);
  }
  if (paraStyle.rightIndentPt && paraStyle.rightIndentPt >= 4) {
    pStyles.push(`margin-right: ${paraStyle.rightIndentPt}pt`);
  }
  if (paraStyle.spaceBeforePt && paraStyle.spaceBeforePt >= 1) {
    pStyles.push(`margin-top: ${paraStyle.spaceBeforePt}pt`);
  }
  if (paraStyle.spaceAfterPt && paraStyle.spaceAfterPt >= 1) {
    pStyles.push(`margin-bottom: ${paraStyle.spaceAfterPt}pt`);
  }

  if (paraStyle.lineHeight) {
    pStyles.push(`line-height: ${paraStyle.lineHeight}`);
  }

  const styleAttr = pStyles.length > 0 ? ` style="${pStyles.join("; ")}"` : "";
  const tabsAttr =
    paraStyle.tabStops && paraStyle.tabStops.length > 0
      ? ` data-tab-stops='${JSON.stringify(paraStyle.tabStops)}'`
      : "";
  const headingLvl = !listTag
    ? detectHeadingLevel(pStyleId, resolved.name, paraStyle)
    : undefined;

  // If paragraph is empty/blank with a bottom border, emit a crisp divider line shape
  const strippedText = content.replace(/<[^>]+>/g, "").replace(/&nbsp;/g, "").trim();
  if (paraStyle.hasBottomBorder && !strippedText && !content.includes("<img")) {
    const shapeType = inTableCell ? "line-short" : "line-full";
    const width = inTableCell ? 140 : 560;
    const align = paraStyle.align ?? "center";
    return {
      html: `<div data-docx-shape="true" data-shape-type="${shapeType}" data-width="${width}" data-height="12" data-fill="transparent" data-stroke="#0F172A" data-stroke-width="1" data-align="${align}" data-label=""></div>`,
    };
  }

  // If paragraph contains ONLY a standalone inline line shape, hoist it cleanly as a block shape
  if (
    content.startsWith('<div data-docx-shape="true"') &&
    content.endsWith("</div>") &&
    !strippedText
  ) {
    return { html: content };
  }

  const tag = headingLvl ? `h${headingLvl}` : "p";
  return {
    html: `<${tag}${styleAttr}${tabsAttr}>${content}</${tag}>`,
    listTag,
    numId,
  };
}

function renderTableHtml(tblNode: XmlNode, ctx: ImportContext): string {
  const tblPr = getChild(tblNode, "w:tblPr");
  const tblStyleId = getChild(tblPr, "w:tblStyle")?.attrs["w:val"];
  const directBorders = inspectTableBorders(getChild(tblPr, "w:tblBorders"));
  const styleBorders = resolveTableStyleBorders(ctx.styles, tblStyleId);

  const rowNodes = getChildren(tblNode, "w:tr");
  if (rowNodes.length === 0) return "";

  // Check if any cell explicitly declares visible borders
  let cellHasVisibleBorder = false;
  for (const tr of rowNodes) {
    for (const tc of getChildren(tr, "w:tc")) {
      const tcBorders = inspectTableBorders(getChild(getChild(tc, "w:tcPr"), "w:tcBorders"));
      if (tcBorders.visible) {
        cellHasVisibleBorder = true;
        break;
      }
    }
    if (cellHasVisibleBorder) break;
  }

  // Borderless if explicitly none/nil OR no visible border anywhere in table/style/cells
  const hasVisibleBorder = directBorders.explicit
    ? directBorders.visible || cellHasVisibleBorder
    : styleBorders.visible || cellHasVisibleBorder;

  const gridCols = getChildren(getChild(tblNode, "w:tblGrid"), "w:gridCol")
    .map((col) => Number(col.attrs["w:w"]))
    .filter((w) => Number.isFinite(w) && w > 0);
  const totalGridW = gridCols.reduce((sum, w) => sum + w, 0);

  const rowsHtml: string[] = [];

  for (const tr of rowNodes) {
    const tcNodes = getChildren(tr, "w:tc");
    let gridCursor = 0;
    const cellsHtml: string[] = [];

    for (const tc of tcNodes) {
      const tcPr = getChild(tc, "w:tcPr");
      const span = Math.max(
        1,
        Number(getChild(tcPr, "w:gridSpan")?.attrs["w:val"] ?? "1") || 1
      );

      let widthPct: number | null = null;
      const tcW = getChild(tcPr, "w:tcW");
      const rawW = (tcW?.attrs["w:w"] ?? "").trim();
      const wType = (tcW?.attrs["w:type"] ?? "").toLowerCase();
      if (rawW.endsWith("%")) {
        const parsedPct = parseFloat(rawW);
        if (Number.isFinite(parsedPct) && parsedPct > 0) {
          widthPct = Math.round(parsedPct * 10) / 10;
        }
      } else if (wType === "pct") {
        const wVal = Number(rawW);
        if (Number.isFinite(wVal) && wVal > 0) {
          widthPct = Math.round((wVal / 50) * 10) / 10;
        }
      } else if (totalGridW > 0 && gridCursor < gridCols.length) {
        let spanSum = 0;
        for (let k = 0; k < span && gridCursor + k < gridCols.length; k++) {
          spanSum += gridCols[gridCursor + k];
        }
        if (spanSum > 0) {
          widthPct = Math.round((spanSum / totalGridW) * 1000) / 10;
        }
      }
      gridCursor += span;

      const cellStyles: string[] = [];
      if (widthPct && widthPct > 0 && widthPct <= 100) {
        cellStyles.push(`width: ${widthPct}%`);
      }

      const shdFill = getChild(tcPr, "w:shd")?.attrs["w:fill"];
      if (
        shdFill &&
        /^[0-9a-fA-F]{6}$/.test(shdFill) &&
        shdFill.toUpperCase() !== "FFFFFF"
      ) {
        cellStyles.push(`background-color: #${shdFill.toUpperCase()}`);
      }

      const attrs: string[] = [];
      if (span > 1) attrs.push(`colspan="${span}"`);
      if (cellStyles.length > 0) attrs.push(`style="${cellStyles.join("; ")}"`);

      const cellBlocks = renderBlockSequence(tc.children, ctx, true);
      cellsHtml.push(
        `<td${attrs.length > 0 ? " " + attrs.join(" ") : ""}>${cellBlocks || "<p><br></p>"}</td>`
      );
    }

    rowsHtml.push(`<tr>${cellsHtml.join("")}</tr>`);
  }

  const layoutAttr = hasVisibleBorder ? "" : ' data-layout="borderless"';
  return `<table${layoutAttr}><tbody>${rowsHtml.join("")}</tbody></table>`;
}

function renderBlockSequence(
  nodes: XmlNode[],
  ctx: ImportContext,
  inTableCell = false
): string {
  const parts: string[] = [];
  let activeListTag: "ul" | "ol" | null = null;
  let activeNumId: string | null = null;
  let listItems: string[] = [];

  const flushList = () => {
    if (activeListTag && listItems.length > 0) {
      parts.push(
        `<${activeListTag}>${listItems.map((item) => `<li>${item}</li>`).join("")}</${activeListTag}>`
      );
    }
    activeListTag = null;
    activeNumId = null;
    listItems = [];
  };

  for (const node of nodes) {
    if (node.tag === "w:p") {
      const rendered = renderParagraphHtml(node, ctx, undefined, inTableCell);
      if (rendered.listTag && rendered.numId) {
        if (
          activeListTag === rendered.listTag &&
          activeNumId === rendered.numId
        ) {
          listItems.push(rendered.html);
        } else {
          flushList();
          activeListTag = rendered.listTag;
          activeNumId = rendered.numId;
          listItems.push(rendered.html);
        }
      } else {
        flushList();
        parts.push(rendered.html);
      }
    } else if (node.tag === "w:tbl") {
      flushList();
      const tableHtml = renderTableHtml(node, ctx);
      if (tableHtml) parts.push(tableHtml);
    } else if (node.tag === "w:sdt") {
      const sdtContent = getChild(node, "w:sdtContent");
      if (sdtContent) {
        flushList();
        parts.push(renderBlockSequence(sdtContent.children, ctx));
      }
    }
  }

  flushList();
  return parts.join("\n");
}

function extractMargins(body: XmlNode): PageMarginsMm | undefined {
  const sectPr = getChild(body, "w:sectPr");
  const pgMar = getChild(sectPr, "w:pgMar");
  if (!pgMar) return undefined;

  const top = Number(pgMar.attrs["w:top"]);
  const bottom = Number(pgMar.attrs["w:bottom"]);
  const left = Number(pgMar.attrs["w:left"]);
  const right = Number(pgMar.attrs["w:right"]);

  if (
    !Number.isFinite(top) ||
    !Number.isFinite(bottom) ||
    !Number.isFinite(left) ||
    !Number.isFinite(right)
  ) {
    return undefined;
  }

  const clamp = (mm: number) => Math.max(10, Math.min(50, mm));
  return {
    top: clamp(twipToMm(top)),
    bottom: clamp(twipToMm(bottom)),
    left: clamp(twipToMm(left)),
    right: clamp(twipToMm(right)),
  };
}

function extractSectionConfig(body: XmlNode): {
  margins?: PageMarginsMm;
  configPartial: Partial<DocxDocumentConfig>;
} {
  const sectPr = getChild(body, "w:sectPr");
  if (!sectPr) return { configPartial: {} };
  const configPartial: Partial<DocxDocumentConfig> = {};

  const pgSz = getChild(sectPr, "w:pgSz");
  if (pgSz) {
    const orient = (pgSz.attrs["w:orient"] ?? "").toLowerCase();
    const w = Number(pgSz.attrs["w:w"]);
    const h = Number(pgSz.attrs["w:h"]);
    if (orient === "landscape" || (Number.isFinite(w) && Number.isFinite(h) && w > h)) {
      configPartial.orientation = "landscape";
    } else {
      configPartial.orientation = "portrait";
    }
    const maxDimMm = Number.isFinite(w) && Number.isFinite(h) ? twipToMm(Math.max(w, h)) : 297;
    if (Math.abs(maxDimMm - 210) <= 6) configPartial.paperSize = "A5";
    else if (Math.abs(maxDimMm - 279) <= 6) configPartial.paperSize = "Letter";
    else configPartial.paperSize = "A4";
  }

  const colsEl = getChild(sectPr, "w:cols");
  const numCols = Number(colsEl?.attrs["w:num"] ?? "1");
  if (numCols === 2 || numCols === 3) configPartial.columns = numCols;

  if (getChild(sectPr, "w:titlePg")) {
    configPartial.differentFirstPage = true;
  }

  const margins = extractMargins(body);
  if (margins) configPartial.margins = margins;
  return { margins, configPartial };
}

export interface OoxmlImportOutput {
  html: string;
  margins?: PageMarginsMm;
  configPartial?: Partial<DocxDocumentConfig>;
}

export async function importOoxmlDocxBytes(
  bytes: Uint8Array
): Promise<OoxmlImportOutput> {
  const zip = await JSZip.loadAsync(bytes);
  const documentXml = await zip.file("word/document.xml")?.async("string");
  if (!documentXml) {
    throw new Error("Thiếu word/document.xml trong tệp DOCX.");
  }

  const [stylesXml, numberingXml, relsXml] = await Promise.all([
    zip.file("word/styles.xml")?.async("string"),
    zip.file("word/numbering.xml")?.async("string"),
    zip.file("word/_rels/document.xml.rels")?.async("string"),
  ]);

  const rels = parseRelsXml(relsXml);
  const mediaDataUrls = new Map<string, string>();
  for (const [rId, target] of rels.entries()) {
    const normalized = target.startsWith("/")
      ? target.slice(1)
      : target.startsWith("word/")
        ? target
        : `word/${target}`;
    const mime = mimeFromPath(normalized);
    if (!mime) continue;
    const file = zip.file(normalized);
    if (!file) continue;
    const base64 = await file.async("base64");
    mediaDataUrls.set(rId, `data:${mime};base64,${base64}`);
  }

  const doc = parseXml(documentXml);
  const wDoc = getChild(doc, "w:document");
  const body = getChild(wDoc, "w:body");
  if (!body) {
    throw new Error("Không tìm thấy phần nội dung w:body trong tài liệu.");
  }

  const ctx: ImportContext = {
    styles: parseStylesXml(stylesXml),
    numbering: parseNumberingXml(numberingXml),
    mediaDataUrls,
  };

  const html = renderBlockSequence(body.children, ctx).trim() || "<p></p>";
  const { margins, configPartial } = extractSectionConfig(body);

  return { html, margins, configPartial };
}
