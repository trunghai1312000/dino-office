import JSZip from "jszip";
import type {
  CellSideBorders,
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

function findAllDescendants(
  node: XmlNode,
  tag: string,
  out: XmlNode[] = []
): XmlNode[] {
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

/* -------------------------------------------------------------------------- */
/* Unit conversions                                                           */
/* -------------------------------------------------------------------------- */

function twipToMm(twip: number): number {
  return Math.round((Math.abs(twip) * 254) / 1440) / 10;
}

function twipToPt(twip: number): number {
  return Math.round((twip / 20) * 10) / 10;
}

function twipToPx(twip: number): number {
  return Math.round((twip / 15) * 10) / 10;
}

function emuToPx(emu: number): number {
  return Math.round(emu / 9525);
}

function cssLengthToPx(raw?: string): number | null {
  if (!raw) return null;
  const m = raw.trim().match(/^(-?[\d.]+)\s*(pt|in|cm|mm|px|emu)?$/i);
  if (!m) return null;
  const num = Number(m[1]);
  if (!Number.isFinite(num)) return null;
  const unit = (m[2] ?? "pt").toLowerCase();
  switch (unit) {
    case "px":
      return num;
    case "pt":
      return num * (96 / 72);
    case "in":
      return num * 96;
    case "cm":
      return num * (96 / 2.54);
    case "mm":
      return num * (96 / 25.4);
    case "emu":
      return num / 9525;
    default:
      return null;
  }
}

function parseVmlStyleMap(styleStr?: string): Record<string, string> {
  const map: Record<string, string> = {};
  if (!styleStr) return map;
  for (const part of styleStr.split(";")) {
    const colon = part.indexOf(":");
    if (colon === -1) continue;
    const key = part.slice(0, colon).trim().toLowerCase();
    const val = part.slice(colon + 1).trim();
    if (key && val) map[key] = val;
  }
  return map;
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
  const sz = el.attrs["w:sz"] !== undefined ? Number(el.attrs["w:sz"]) : 4;
  if (Number.isFinite(sz) && sz === 0) return false;
  return true;
}

function borderNodeToCss(el: XmlNode | undefined): string | undefined {
  if (!el) return undefined;
  const val = (el.attrs["w:val"] ?? "").toLowerCase();
  if (!val || val === "none" || val === "nil") return "none";
  const szRaw = el.attrs["w:sz"] !== undefined ? Number(el.attrs["w:sz"]) : 4;
  if (Number.isFinite(szRaw) && szRaw === 0) return "none";
  // w:sz is in eighths of a point; 1pt = 96/72 px => widthPx = (sz/8) * (4/3) = sz/6
  const widthPx = Math.max(0.75, Math.round(((szRaw || 4) / 6) * 4) / 4);
  const colorRaw = el.attrs["w:color"];
  const color =
    colorRaw && /^[0-9a-fA-F]{6}$/.test(colorRaw)
      ? `#${colorRaw.toUpperCase()}`
      : colorRaw?.toLowerCase() === "auto" || !colorRaw
        ? "#0F172A"
        : colorRaw;
  const lineStyle =
    val === "dashed" || val === "dashdotstroked"
      ? "dashed"
      : val === "dotted"
        ? "dotted"
        : val === "double"
          ? "double"
          : "solid";
  return `${widthPx}px ${lineStyle} ${color}`;
}

/* -------------------------------------------------------------------------- */
/* Border & table margin models                                               */
/* -------------------------------------------------------------------------- */

interface ParsedTableBorders {
  top?: string;
  bottom?: string;
  left?: string;
  right?: string;
  insideH?: string;
  insideV?: string;
  explicit: boolean;
}

interface ParsedCellMargins {
  top?: number;
  bottom?: number;
  left?: number;
  right?: number;
}

function parseTableBordersNode(
  bordersNode: XmlNode | undefined
): ParsedTableBorders {
  const res: ParsedTableBorders = { explicit: false };
  if (!bordersNode) return res;

  const top = getChild(bordersNode, "w:top");
  const bottom = getChild(bordersNode, "w:bottom");
  const left =
    getChild(bordersNode, "w:left") ?? getChild(bordersNode, "w:start");
  const right =
    getChild(bordersNode, "w:right") ?? getChild(bordersNode, "w:end");
  const insideH = getChild(bordersNode, "w:insideH");
  const insideV = getChild(bordersNode, "w:insideV");

  if (top) {
    res.top = borderNodeToCss(top);
    res.explicit = true;
  }
  if (bottom) {
    res.bottom = borderNodeToCss(bottom);
    res.explicit = true;
  }
  if (left) {
    res.left = borderNodeToCss(left);
    res.explicit = true;
  }
  if (right) {
    res.right = borderNodeToCss(right);
    res.explicit = true;
  }
  if (insideH) {
    res.insideH = borderNodeToCss(insideH);
    res.explicit = true;
  }
  if (insideV) {
    res.insideV = borderNodeToCss(insideV);
    res.explicit = true;
  }

  return res;
}

function mergeTableBorders(
  base: ParsedTableBorders,
  override: ParsedTableBorders
): ParsedTableBorders {
  return {
    top: override.top ?? base.top,
    bottom: override.bottom ?? base.bottom,
    left: override.left ?? base.left,
    right: override.right ?? base.right,
    insideH: override.insideH ?? base.insideH,
    insideV: override.insideV ?? base.insideV,
    explicit: base.explicit || override.explicit,
  };
}

function hasAnyVisibleTableBorder(borders: ParsedTableBorders): boolean {
  const vals = [
    borders.top,
    borders.bottom,
    borders.left,
    borders.right,
    borders.insideH,
    borders.insideV,
  ];
  return vals.some((v) => Boolean(v && v !== "none"));
}

function parseCellMarginLengthPx(el: XmlNode | undefined): number | undefined {
  if (!el) return undefined;
  const raw = Number(el.attrs["w:w"]);
  if (!Number.isFinite(raw) || raw < 0) return undefined;
  const type = (el.attrs["w:type"] ?? "dxa").toLowerCase();
  if (type === "nil") return 0;
  return Math.round(twipToPx(raw) * 10) / 10;
}

function parseCellMarginsNode(
  marNode: XmlNode | undefined
): ParsedCellMargins | undefined {
  if (!marNode) return undefined;
  const top = parseCellMarginLengthPx(getChild(marNode, "w:top"));
  const bottom = parseCellMarginLengthPx(getChild(marNode, "w:bottom"));
  const left = parseCellMarginLengthPx(
    getChild(marNode, "w:left") ?? getChild(marNode, "w:start")
  );
  const right = parseCellMarginLengthPx(
    getChild(marNode, "w:right") ?? getChild(marNode, "w:end")
  );
  if (
    top === undefined &&
    bottom === undefined &&
    left === undefined &&
    right === undefined
  ) {
    return undefined;
  }
  return { top, bottom, left, right };
}

function parseTblIndPx(tblPr: XmlNode | undefined): number | undefined {
  const indEl = getChild(tblPr, "w:tblInd");
  if (!indEl) return undefined;
  const raw = Number(indEl.attrs["w:w"]);
  if (!Number.isFinite(raw)) return undefined;
  const type = (indEl.attrs["w:type"] ?? "dxa").toLowerCase();
  if (type === "nil") return 0;
  if (type === "dxa" || !indEl.attrs["w:type"]) {
    return twipToPx(raw);
  }
  return undefined;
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
  isDefault?: boolean;
  rPr: RunStyle;
  pPr: ParagraphStyle;
  tblBorders?: ParsedTableBorders;
  tblCellMar?: ParsedCellMargins;
  tblIndPx?: number;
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
      darkgray: "#CBD5E1",
      darkyellow: "#FDE68A",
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
    case "thaidistribute":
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
    if (ind.attrs["w:firstLine"] !== undefined) {
      const firstLine = Number(ind.attrs["w:firstLine"]);
      if (Number.isFinite(firstLine) && firstLine >= 0) {
        style.firstLineIndentPt = firstLine === 0 ? 0 : twipToPt(firstLine);
        if (firstLine > 0) style.hangingIndentPt = 0;
      }
    }
    if (ind.attrs["w:hanging"] !== undefined) {
      const hanging = Number(ind.attrs["w:hanging"]);
      if (Number.isFinite(hanging) && hanging >= 0) {
        style.hangingIndentPt = hanging === 0 ? 0 : twipToPt(hanging);
        if (hanging > 0) style.firstLineIndentPt = 0;
      }
    }
    const leftRaw = ind.attrs["w:left"] ?? ind.attrs["w:start"];
    if (leftRaw !== undefined) {
      const left = Number(leftRaw);
      if (Number.isFinite(left) && left >= 0) {
        style.leftIndentPt = left === 0 ? 0 : twipToPt(left);
      }
    }
    const rightRaw = ind.attrs["w:right"] ?? ind.attrs["w:end"];
    if (rightRaw !== undefined) {
      const right = Number(rightRaw);
      if (Number.isFinite(right) && right >= 0) {
        style.rightIndentPt = right === 0 ? 0 : twipToPt(right);
      }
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
      const tAlign: TabStopAlign =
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
        align: tAlign,
        leader,
      });
    }
    if (stops.length > 0) style.tabStops = stops;
  }

  const spacing = getChild(pPr, "w:spacing");
  if (spacing) {
    if (spacing.attrs["w:before"] !== undefined) {
      const beforeTwip = Number(spacing.attrs["w:before"]);
      if (Number.isFinite(beforeTwip) && beforeTwip >= 0) {
        style.spaceBeforePt = beforeTwip === 0 ? 0 : twipToPt(beforeTwip);
      }
    }
    if (spacing.attrs["w:after"] !== undefined) {
      const afterTwip = Number(spacing.attrs["w:after"]);
      if (Number.isFinite(afterTwip) && afterTwip >= 0) {
        style.spaceAfterPt = afterTwip === 0 ? 0 : twipToPt(afterTwip);
      }
    }
    if (spacing.attrs["w:line"] !== undefined) {
      const lineVal = Number(spacing.attrs["w:line"]);
      const rule = (spacing.attrs["w:lineRule"] ?? "auto").toLowerCase();
      if (Number.isFinite(lineVal) && lineVal > 0) {
        if (rule === "exact" || rule === "atleast") {
          style.lineHeight = `${twipToPt(lineVal)}pt`;
        } else {
          const ratio = Math.max(
            0.8,
            Math.min(3.0, Math.round((lineVal / 240) * 100) / 100)
          );
          style.lineHeight = String(ratio);
        }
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

interface ParsedStyles {
  defaultRun: RunStyle;
  defaultParagraph: ParagraphStyle;
  defaultParagraphStyleId?: string;
  defaultCharacterStyleId?: string;
  defaultTableStyleId?: string;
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

    const type = (sNode.attrs["w:type"] ?? "paragraph").toLowerCase();
    const isDefaultRaw = (sNode.attrs["w:default"] ?? "").toLowerCase();
    const isDefault = isDefaultRaw === "1" || isDefaultRaw === "true";

    const tblPr = getChild(sNode, "w:tblPr");
    const tblBorders = parseTableBordersNode(getChild(tblPr, "w:tblBorders"));
    const tblCellMar = parseCellMarginsNode(getChild(tblPr, "w:tblCellMar"));
    const tblIndPx = parseTblIndPx(tblPr);

    const entry: StyleEntry = {
      styleId,
      name: getChild(sNode, "w:name")?.attrs["w:val"],
      type,
      basedOn: getChild(sNode, "w:basedOn")?.attrs["w:val"],
      isDefault,
      rPr: extractRunStyle(getChild(sNode, "w:rPr")),
      pPr: extractParagraphStyle(getChild(sNode, "w:pPr")),
      tblBorders: tblBorders.explicit ? tblBorders : undefined,
      tblCellMar,
      tblIndPx,
    };
    result.styles.set(styleId, entry);

    if (isDefault) {
      if (type === "paragraph") result.defaultParagraphStyleId = styleId;
      else if (type === "character") result.defaultCharacterStyleId = styleId;
      else if (type === "table") result.defaultTableStyleId = styleId;
    }
  }

  if (!result.defaultParagraphStyleId && result.styles.has("Normal")) {
    result.defaultParagraphStyleId = "Normal";
  }

  return result;
}

function mergeDefined<T extends object>(target: T, source: Partial<T>): T {
  const out = { ...target };
  for (const [k, v] of Object.entries(source)) {
    if (v !== undefined) {
      (out as Record<string, unknown>)[k] = v;
    }
  }
  return out;
}

function resolveStyleChain(
  parsed: ParsedStyles,
  styleId?: string,
  kind: "paragraph" | "character" | "table" = "paragraph"
): { run: RunStyle; para: ParagraphStyle; name?: string } {
  let run: RunStyle = kind === "character" ? {} : { ...parsed.defaultRun };
  let para: ParagraphStyle =
    kind === "character" ? {} : { ...parsed.defaultParagraph };

  const effectiveStyleId =
    styleId ??
    (kind === "paragraph"
      ? parsed.defaultParagraphStyleId
      : kind === "table"
        ? parsed.defaultTableStyleId
        : undefined);

  if (!effectiveStyleId) return { run, para };

  const chain: StyleEntry[] = [];
  const visited = new Set<string>();
  let curr: string | undefined = effectiveStyleId;
  while (curr && !visited.has(curr)) {
    visited.add(curr);
    const entry = parsed.styles.get(curr);
    if (!entry) break;
    chain.unshift(entry);
    curr = entry.basedOn;
  }

  for (const item of chain) {
    run = mergeDefined(run, item.rPr);
    para = mergeDefined(para, item.pPr);
  }

  return {
    run,
    para,
    name: parsed.styles.get(effectiveStyleId)?.name,
  };
}

function resolveTableStyleProps(
  parsed: ParsedStyles,
  styleId?: string
): {
  borders: ParsedTableBorders;
  cellMar?: ParsedCellMargins;
  tblIndPx?: number;
} {
  const effectiveId = styleId ?? parsed.defaultTableStyleId;
  let borders: ParsedTableBorders = { explicit: false };
  let cellMar: ParsedCellMargins | undefined;
  let tblIndPx: number | undefined;
  if (!effectiveId) return { borders, cellMar, tblIndPx };

  const chain: StyleEntry[] = [];
  const visited = new Set<string>();
  let curr: string | undefined = effectiveId;
  while (curr && !visited.has(curr)) {
    visited.add(curr);
    const entry = parsed.styles.get(curr);
    if (!entry) break;
    chain.unshift(entry);
    curr = entry.basedOn;
  }

  for (const entry of chain) {
    if (entry.tblBorders) {
      borders = mergeTableBorders(borders, entry.tblBorders);
    }
    if (entry.tblCellMar) {
      cellMar = { ...(cellMar ?? {}), ...entry.tblCellMar };
    }
    if (entry.tblIndPx !== undefined) {
      tblIndPx = entry.tblIndPx;
    }
  }

  return { borders, cellMar, tblIndPx };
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

function parseDefaultTabStopCm(settingsXml?: string): number {
  if (!settingsXml) return 1.27;
  const doc = parseXml(settingsXml);
  const settings = getChild(doc, "w:settings");
  const dts = getChild(settings, "w:defaultTabStop");
  const twip = Number(dts?.attrs["w:val"]);
  if (Number.isFinite(twip) && twip > 0) {
    return Math.round(((twip / 1440) * 2.54) * 100) / 100;
  }
  return 1.27;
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
/* Whitespace preservation & Drawing/VML helpers                              */
/* -------------------------------------------------------------------------- */

function preserveSpacesHtml(
  rawText: string,
  isRunBoundaryPreserve: boolean
): string {
  const escaped = escapeHtml(rawText);
  // Convert runs of 2+ ASCII spaces into " " + "&nbsp;"*(n-1) so wrapping works
  // while ProseMirror DOMParser keeps the exact visual gap.
  let out = escaped.replace(/ {2,}/g, (spaces) => {
    return " " + "&nbsp;".repeat(spaces.length - 1);
  });

  if (isRunBoundaryPreserve) {
    if (out.startsWith(" ")) {
      out = "&nbsp;" + out.slice(1);
    }
    if (out.endsWith(" ") && out.length > 1) {
      out = out.slice(0, -1) + "&nbsp;";
    }
  }

  return out;
}

function extractImageExtentPx(container: XmlNode): {
  widthPx?: number;
  heightPx?: number;
} {
  const wpExtent = findFirstDescendant(container, "wp:extent");
  if (wpExtent) {
    const cx = Number(wpExtent.attrs["cx"]);
    const cy = Number(wpExtent.attrs["cy"]);
    const widthPx = Number.isFinite(cx) && cx > 0 ? emuToPx(cx) : undefined;
    const heightPx = Number.isFinite(cy) && cy > 0 ? emuToPx(cy) : undefined;
    if (widthPx !== undefined || heightPx !== undefined) {
      return { widthPx, heightPx };
    }
  }

  const aExt = findFirstDescendant(container, "a:ext");
  if (aExt) {
    const cx = Number(aExt.attrs["cx"]);
    const cy = Number(aExt.attrs["cy"]);
    const widthPx = Number.isFinite(cx) && cx > 0 ? emuToPx(cx) : undefined;
    const heightPx = Number.isFinite(cy) && cy > 0 ? emuToPx(cy) : undefined;
    if (widthPx !== undefined || heightPx !== undefined) {
      return { widthPx, heightPx };
    }
  }

  const vShape =
    findFirstDescendant(container, "v:shape") ??
    findFirstDescendant(container, "v:rect");
  if (vShape?.attrs["style"]) {
    const styleMap = parseVmlStyleMap(vShape.attrs["style"]);
    const w = cssLengthToPx(styleMap["width"]);
    const h = cssLengthToPx(styleMap["height"]);
    const widthPx = w && w > 0 ? Math.round(w) : undefined;
    const heightPx = h && h > 0 ? Math.round(h) : undefined;
    if (widthPx !== undefined || heightPx !== undefined) {
      return { widthPx, heightPx };
    }
  }

  return {};
}

function extractHorizontalLineShape(
  container: XmlNode,
  inTableCell: boolean,
  paraAlign?: "left" | "center" | "right" | "justify"
): string | null {
  const vLine = findFirstDescendant(container, "v:line");
  const prstGeom = findFirstDescendant(container, "a:prstGeom");
  const prst = (prstGeom?.attrs["prst"] ?? "").toLowerCase();
  const isDrawingLine = prst === "line" || prst === "straightconnector1";

  const vFlat =
    findFirstDescendant(container, "v:rect") ??
    findFirstDescendant(container, "v:shape");
  let isFlatRectLine = false;
  let flatWidthPx: number | null = null;
  if (vFlat?.attrs["style"]) {
    const sMap = parseVmlStyleMap(vFlat.attrs["style"]);
    const wPx = cssLengthToPx(sMap["width"]);
    const hPx = cssLengthToPx(sMap["height"]);
    if (wPx && wPx >= 20 && hPx !== null && hPx <= 8) {
      isFlatRectLine = true;
      flatWidthPx = wPx;
    }
  }

  if (!vLine && !isDrawingLine && !isFlatRectLine) return null;

  let widthPx = inTableCell ? 140 : 240;
  let strokeColor = "#0F172A";
  let strokeWidth = 1;

  if (vLine) {
    const fromAttr = vLine.attrs["from"];
    const toAttr = vLine.attrs["to"];
    if (fromAttr && toAttr) {
      const fx = cssLengthToPx(fromAttr.split(",")[0]);
      const tx = cssLengthToPx(toAttr.split(",")[0]);
      if (fx !== null && tx !== null && Math.abs(tx - fx) >= 12) {
        widthPx = Math.round(Math.abs(tx - fx));
      }
    }
    if (vLine.attrs["style"]) {
      const sMap = parseVmlStyleMap(vLine.attrs["style"]);
      const wPx = cssLengthToPx(sMap["width"]);
      if (wPx && wPx >= 12) widthPx = Math.round(wPx);
    }
    const sc = vLine.attrs["strokecolor"];
    if (sc && /^#[0-9a-fA-F]{3,6}$/.test(sc)) strokeColor = sc.toUpperCase();
    const sw = cssLengthToPx(vLine.attrs["strokeweight"]);
    if (sw && sw > 0) strokeWidth = Math.max(0.75, Math.round(sw * 10) / 10);
  } else if (isDrawingLine) {
    const ext = extractImageExtentPx(container);
    if (ext.widthPx && ext.widthPx >= 12) {
      widthPx = ext.widthPx;
    }
    const ln = findFirstDescendant(container, "a:ln");
    if (ln) {
      const lnW = Number(ln.attrs["w"]);
      if (Number.isFinite(lnW) && lnW > 0) {
        strokeWidth = Math.max(0.75, Math.round((lnW / 9525) * 10) / 10);
      }
      const srgb = findFirstDescendant(ln, "a:srgbClr")?.attrs["val"];
      if (srgb && /^[0-9a-fA-F]{6}$/.test(srgb)) {
        strokeColor = `#${srgb.toUpperCase()}`;
      }
    }
  } else if (isFlatRectLine && flatWidthPx) {
    widthPx = Math.round(flatWidthPx);
    const sc = vFlat?.attrs["strokecolor"] ?? vFlat?.attrs["fillcolor"];
    if (sc && /^#[0-9a-fA-F]{3,6}$/.test(sc)) strokeColor = sc.toUpperCase();
  }

  widthPx = Math.max(30, Math.min(640, widthPx));
  const align =
    paraAlign === "left" || paraAlign === "right" ? paraAlign : "center";
  const shapeType = widthPx >= 420 && !inTableCell ? "line-full" : "line-short";

  return `<div data-docx-shape="true" data-shape-type="${shapeType}" data-width="${widthPx}" data-height="12" data-fill="transparent" data-stroke="${strokeColor}" data-stroke-width="${strokeWidth}" data-align="${align}" data-label=""></div>`;
}

/* -------------------------------------------------------------------------- */
/* OOXML Element → HTML conversion                                            */
/* -------------------------------------------------------------------------- */

interface ImportContext {
  styles: ParsedStyles;
  numbering: Map<string, "ul" | "ol">;
  mediaDataUrls: Map<string, string>;
  defaultTabStopCm: number;
  listCounters: Map<string, number>;
}

interface RenderedRunResult {
  inlineHtml: string;
  imageBlocks: string[];
  afterBlocks: string[];
}

function processGraphicNode(
  graphicNode: XmlNode,
  ctx: ImportContext,
  paraAlign: "left" | "center" | "right" | "justify" | undefined,
  inTableCell: boolean
): { inlineHtml?: string; imageBlock?: string; afterBlock?: string } {
  const blip = findFirstDescendant(graphicNode, "a:blip");
  const vImg = findFirstDescendant(graphicNode, "v:imagedata");
  const rId = blip?.attrs["r:embed"] ?? vImg?.attrs["r:id"];

  if (rId && ctx.mediaDataUrls.has(rId)) {
    const ext = extractImageExtentPx(graphicNode);
    const align =
      paraAlign === "center" || paraAlign === "right" ? paraAlign : "left";
    const styleParts: string[] = [];
    const attrs: string[] = [
      `src="${ctx.mediaDataUrls.get(rId)}"`,
      `alt="Ảnh trong tài liệu"`,
      `data-align="${align}"`,
    ];
    if (ext.widthPx && ext.widthPx > 0) {
      attrs.push(`data-width-px="${ext.widthPx}"`);
      styleParts.push(`width: ${ext.widthPx}px`);
    }
    if (ext.heightPx && ext.heightPx > 0) {
      attrs.push(`data-height-px="${ext.heightPx}"`);
      styleParts.push(`height: ${ext.heightPx}px`);
    }
    if (align === "center") {
      styleParts.push("display: block; margin-left: auto; margin-right: auto");
    } else if (align === "right") {
      styleParts.push("display: block; margin-left: auto; margin-right: 0");
    }
    if (styleParts.length > 0) {
      attrs.push(`style="${styleParts.join("; ")}"`);
    }
    const imgHtml = `<img ${attrs.join(" ")} />`;
    return { inlineHtml: imgHtml, imageBlock: imgHtml };
  }

  const lineShape = extractHorizontalLineShape(
    graphicNode,
    inTableCell,
    paraAlign
  );
  if (lineShape) {
    return { afterBlock: lineShape };
  }

  return {};
}

function renderRunHtml(
  rNode: XmlNode,
  baseStyle: RunStyle,
  ctx: ImportContext,
  opts: {
    paraTabStops?: TabStopDef[];
    paraAlign?: "left" | "center" | "right" | "justify";
    inTableCell?: boolean;
    hasSiblingRuns?: boolean;
    tabCounter?: { idx: number };
  }
): RenderedRunResult {
  const rPr = getChild(rNode, "w:rPr");
  const rStyleId = getChild(rPr, "w:rStyle")?.attrs["w:val"];
  const charResolved = resolveStyleChain(ctx.styles, rStyleId, "character");
  const direct = extractRunStyle(rPr);

  const merged: RunStyle = mergeDefined(
    mergeDefined(baseStyle, charResolved.run),
    direct
  );

  let inner = "";
  const imageBlocks: string[] = [];
  const afterBlocks: string[] = [];
  const tabCounter = opts.tabCounter ?? { idx: 0 };

  const makeTabSpan = () => {
    const stop = opts.paraTabStops?.[tabCounter.idx] ?? opts.paraTabStops?.[opts.paraTabStops.length - 1];
    tabCounter.idx += 1;
    const leader = stop?.leader ?? "none";
    const posAttr = stop?.posCm ? ` data-pos-cm="${stop.posCm}"` : "";
    const defAttr =
      Math.abs(ctx.defaultTabStopCm - 1.27) > 0.02
        ? ` data-default-tab-cm="${ctx.defaultTabStopCm}"`
        : "";
    return `<span data-tab-stop="true" data-leader="${leader}"${posAttr}${defAttr} class="vn-tab-stop vn-tab-leader-${leader}" style="min-width: 0px">\t</span>`;
  };

  for (const child of rNode.children) {
    if (child.tag === "w:t") {
      const rawText = collectNodeText(child);
      const xmlSpacePreserve =
        child.attrs["xml:space"]?.toLowerCase() === "preserve" ||
        Boolean(opts.hasSiblingRuns);
      if (rawText.includes("\t")) {
        inner += rawText
          .split("\t")
          .map((seg) => preserveSpacesHtml(seg, xmlSpacePreserve))
          .join(makeTabSpan());
      } else {
        inner += preserveSpacesHtml(rawText, xmlSpacePreserve);
      }
    } else if (child.tag === "w:br") {
      if (child.attrs["w:type"] === "page") {
        afterBlocks.push('<div data-page-break="true"></div>');
      } else {
        inner += "<br>";
      }
    } else if (child.tag === "w:tab") {
      inner += makeTabSpan();
    } else if (child.tag === "mc:AlternateContent") {
      const choice = getChild(child, "mc:Choice");
      const fallback = getChild(child, "mc:Fallback");
      const tryBranch = (branch: XmlNode | undefined): boolean => {
        if (!branch) return false;
        const graphic =
          findFirstDescendant(branch, "w:drawing") ??
          findFirstDescendant(branch, "w:pict");
        if (!graphic) return false;
        const gRes = processGraphicNode(
          graphic,
          ctx,
          opts.paraAlign,
          Boolean(opts.inTableCell)
        );
        if (gRes.inlineHtml) {
          inner += gRes.inlineHtml;
          if (gRes.imageBlock) imageBlocks.push(gRes.imageBlock);
          return true;
        }
        if (gRes.afterBlock) {
          afterBlocks.push(gRes.afterBlock);
          return true;
        }
        return false;
      };
      if (!tryBranch(choice)) {
        tryBranch(fallback);
      }
    } else if (child.tag === "w:drawing" || child.tag === "w:pict") {
      const gRes = processGraphicNode(
        child,
        ctx,
        opts.paraAlign,
        Boolean(opts.inTableCell)
      );
      if (gRes.inlineHtml) {
        inner += gRes.inlineHtml;
        if (gRes.imageBlock) imageBlocks.push(gRes.imageBlock);
      }
      if (gRes.afterBlock) {
        afterBlocks.push(gRes.afterBlock);
      }
    }
  }

  if (!inner) return { inlineHtml: "", imageBlocks, afterBlocks };

  const isOnlyImage =
    imageBlocks.length === 1 &&
    inner.trim() === imageBlocks[0] &&
    !inner.includes("<br>");
  if (isOnlyImage) {
    return { inlineHtml: inner, imageBlocks, afterBlocks };
  }

  const spanStyles: string[] = [];
  if (merged.fontSizePt && Math.abs(merged.fontSizePt - 13) > 0.1) {
    spanStyles.push(`font-size: ${merged.fontSizePt}pt`);
  }
  if (
    merged.color &&
    merged.color !== "#000000" &&
    merged.color !== "#0F172A"
  ) {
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

  return { inlineHtml: html, imageBlocks, afterBlocks };
}

function renderParagraphHtml(
  pNode: XmlNode,
  ctx: ImportContext,
  overrideDefaultRun?: RunStyle,
  inTableCell = false
): { html: string; afterBlocks: string[]; listTag?: "ul" | "ol"; numId?: string } {
  const pPr = getChild(pNode, "w:pPr");
  const pStyleId = getChild(pPr, "w:pStyle")?.attrs["w:val"];
  const resolved = resolveStyleChain(ctx.styles, pStyleId, "paragraph");
  const directPara = extractParagraphStyle(pPr);

  const paraStyle: ParagraphStyle = mergeDefined(resolved.para, directPara);
  const directRunDefaults = extractRunStyle(getChild(pPr, "w:rPr"));
  const baseRun: RunStyle = mergeDefined(
    mergeDefined(resolved.run, directRunDefaults),
    overrideDefaultRun ?? {}
  );

  const numPr = getChild(pPr, "w:numPr");
  const numId = getChild(numPr, "w:numId")?.attrs["w:val"];
  const listTag = numId ? ctx.numbering.get(numId) : undefined;

  // Gather runs to detect sibling boundaries for space preservation
  const runChildren = pNode.children.filter(
    (c) =>
      c.tag === "w:r" ||
      c.tag === "w:hyperlink" ||
      c.tag === "w:smartTag" ||
      c.tag === "w:sdt"
  );
  const hasSiblingRuns = runChildren.length > 1;

  let content = "";
  const imageBlocks: string[] = [];
  const afterBlocks: string[] = [];
  const tabCounter = { idx: 0 };

  for (const child of pNode.children) {
    if (child.tag === "w:r") {
      const res = renderRunHtml(child, baseRun, ctx, {
        paraTabStops: paraStyle.tabStops,
        paraAlign: paraStyle.align,
        inTableCell,
        hasSiblingRuns,
        tabCounter,
      });
      content += res.inlineHtml;
      imageBlocks.push(...res.imageBlocks);
      afterBlocks.push(...res.afterBlocks);
    } else if (child.tag === "w:hyperlink") {
      const hRuns = getChildren(child, "w:r");
      for (const hChild of hRuns) {
        const res = renderRunHtml(hChild, baseRun, ctx, {
          paraTabStops: paraStyle.tabStops,
          paraAlign: paraStyle.align,
          inTableCell,
          hasSiblingRuns: true,
          tabCounter,
        });
        content += res.inlineHtml;
        imageBlocks.push(...res.imageBlocks);
        afterBlocks.push(...res.afterBlocks);
      }
    } else if (child.tag === "w:smartTag" || child.tag === "w:sdt") {
      const sdtContent = getChild(child, "w:sdtContent") ?? child;
      for (const rNode of findAllDescendants(sdtContent, "w:r")) {
        const res = renderRunHtml(rNode, baseRun, ctx, {
          paraTabStops: paraStyle.tabStops,
          paraAlign: paraStyle.align,
          inTableCell,
          hasSiblingRuns: true,
          tabCounter,
        });
        content += res.inlineHtml;
        imageBlocks.push(...res.imageBlocks);
        afterBlocks.push(...res.afterBlocks);
      }
    }
  }

  const strippedText = content
    .replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/g, "")
    .trim();

  // If paragraph is empty/blank with a bottom border, emit a crisp divider line shape
  if (paraStyle.hasBottomBorder && !strippedText && !content.includes("<img")) {
    const shapeType = inTableCell ? "line-short" : "line-full";
    const width = inTableCell ? 140 : 560;
    const align = paraStyle.align ?? "center";
    return {
      html: `<div data-docx-shape="true" data-shape-type="${shapeType}" data-width="${width}" data-height="12" data-fill="transparent" data-stroke="#0F172A" data-stroke-width="1" data-align="${align}" data-label=""></div>`,
      afterBlocks,
    };
  }

  // If paragraph contains ONLY a single image (no text), hoist cleanly as block <img>
  if (imageBlocks.length === 1 && !strippedText && !content.includes("<br>")) {
    return {
      html: imageBlocks[0],
      afterBlocks,
    };
  }

  // If paragraph contains nothing but hoisted block shapes/breaks, skip emitting empty <p>
  if (!strippedText && !content.includes("<img") && afterBlocks.length > 0) {
    const first = afterBlocks.shift()!;
    return {
      html: first,
      afterBlocks,
    };
  }

  if (!content.trim()) {
    content = "<br>";
  }

  const pStyles: string[] = [];
  if (paraStyle.align) pStyles.push(`text-align: ${paraStyle.align}`);
  if (paraStyle.firstLineIndentPt && paraStyle.firstLineIndentPt >= 2) {
    pStyles.push(`text-indent: ${paraStyle.firstLineIndentPt}pt`);
  } else if (paraStyle.hangingIndentPt && paraStyle.hangingIndentPt >= 2) {
    pStyles.push(`text-indent: -${paraStyle.hangingIndentPt}pt`);
  }
  if (!listTag && paraStyle.leftIndentPt && paraStyle.leftIndentPt >= 2) {
    pStyles.push(`margin-left: ${paraStyle.leftIndentPt}pt`);
  }
  if (paraStyle.rightIndentPt && paraStyle.rightIndentPt >= 2) {
    pStyles.push(`margin-right: ${paraStyle.rightIndentPt}pt`);
  }
  if (paraStyle.spaceBeforePt !== undefined && paraStyle.spaceBeforePt > 0) {
    pStyles.push(`margin-top: ${paraStyle.spaceBeforePt}pt`);
  }
  if (paraStyle.spaceAfterPt !== undefined) {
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
  const borderPresetAttr =
    paraStyle.hasBottomBorder && strippedText
      ? ' data-border-preset="bottom"'
      : "";
  const headingLvl = !listTag
    ? detectHeadingLevel(pStyleId, resolved.name, paraStyle)
    : undefined;

  const tag = headingLvl ? `h${headingLvl}` : "p";
  return {
    html: `<${tag}${styleAttr}${tabsAttr}${borderPresetAttr}>${content}</${tag}>`,
    afterBlocks,
    listTag,
    numId,
  };
}

function getVMergeType(tcPr: XmlNode | undefined): "restart" | "continue" | null {
  const vm = getChild(tcPr, "w:vMerge");
  if (!vm) return null;
  const val = (vm.attrs["w:val"] ?? "").toLowerCase();
  return val === "restart" ? "restart" : "continue";
}

function renderTableHtml(tblNode: XmlNode, ctx: ImportContext): string {
  const tblPr = getChild(tblNode, "w:tblPr");
  const tblStyleId = getChild(tblPr, "w:tblStyle")?.attrs["w:val"];
  const styleProps = resolveTableStyleProps(ctx.styles, tblStyleId);
  const directBorders = parseTableBordersNode(getChild(tblPr, "w:tblBorders"));
  const effectiveBorders = mergeTableBorders(styleProps.borders, directBorders);

  const directCellMar = parseCellMarginsNode(getChild(tblPr, "w:tblCellMar"));
  const effectiveCellMar: ParsedCellMargins = {
    ...(styleProps.cellMar ?? {}),
    ...(directCellMar ?? {}),
  };

  const directTblInd = parseTblIndPx(tblPr);
  const effectiveTblIndPx = directTblInd ?? styleProps.tblIndPx ?? 0;

  const tblWEl = getChild(tblPr, "w:tblW");
  let tableWidthPx: number | undefined;
  let tableWidthPct: number | undefined;
  if (tblWEl) {
    const rawW = (tblWEl.attrs["w:w"] ?? "").trim();
    const wType = (tblWEl.attrs["w:type"] ?? "").toLowerCase();
    if (wType === "dxa" || (!wType && /^\d+$/.test(rawW))) {
      const tw = Number(rawW);
      if (Number.isFinite(tw) && tw > 0) tableWidthPx = Math.round(twipToPx(tw));
    } else if (wType === "pct") {
      const pct = Number(rawW);
      if (Number.isFinite(pct) && pct > 0) {
        tableWidthPct = Math.round((pct / 50) * 10) / 10;
      }
    } else if (rawW.endsWith("%")) {
      const pct = parseFloat(rawW);
      if (Number.isFinite(pct) && pct > 0) {
        tableWidthPct = Math.round(pct * 10) / 10;
      }
    }
  }

  const rowNodes = getChildren(tblNode, "w:tr");
  if (rowNodes.length === 0) return "";

  // Round-trip detection: 1x1 single empty paragraph divider table whose only visible border is bottom/top
  if (rowNodes.length === 1) {
    const tcs = getChildren(rowNodes[0], "w:tc");
    if (tcs.length === 1) {
      const tc = tcs[0];
      const ps = getChildren(tc, "w:p");
      const textOnly = collectNodeText(tc).trim();
      const hasImg = Boolean(findFirstDescendant(tc, "a:blip"));
      if (ps.length === 1 && !textOnly && !hasImg) {
        const tcB = parseTableBordersNode(
          getChild(getChild(tc, "w:tcPr"), "w:tcBorders")
        );
        const visibleBottom = tcB.bottom && tcB.bottom !== "none";
        const visibleTop = tcB.top && tcB.top !== "none";
        const noOthers =
          (!tcB.left || tcB.left === "none") &&
          (!tcB.right || tcB.right === "none");
        if (noOthers && (visibleBottom || visibleTop)) {
          const bSpec = visibleBottom ? tcB.bottom! : tcB.top!;
          const colorMatch = bSpec.match(/#[0-9a-fA-F]{6}/);
          const wMatch = bSpec.match(/([\d.]+)px/);
          const widthPx =
            tableWidthPx ??
            (tableWidthPct ? Math.round((tableWidthPct / 100) * 420) : 140);
          return `<div data-docx-shape="true" data-shape-type="line-short" data-width="${Math.max(30, Math.min(640, widthPx))}" data-height="12" data-fill="transparent" data-stroke="${colorMatch?.[0] ?? "#0F172A"}" data-stroke-width="${wMatch?.[1] ?? "1"}" data-align="center" data-label=""></div>`;
        }
      }
    }
  }

  // Exact column widths from w:tblGrid/w:gridCol
  let gridColsTwip = getChildren(getChild(tblNode, "w:tblGrid"), "w:gridCol")
    .map((col) => Number(col.attrs["w:w"]))
    .filter((w) => Number.isFinite(w) && w > 0);

  // Fallback: compute grid columns from row 0 w:tcW
  if (gridColsTwip.length === 0) {
    const firstCells = getChildren(rowNodes[0], "w:tc");
    const derived: number[] = [];
    for (const tc of firstCells) {
      const tcPr = getChild(tc, "w:tcPr");
      const span = Math.max(
        1,
        Number(getChild(tcPr, "w:gridSpan")?.attrs["w:val"] ?? "1") || 1
      );
      const tcW = getChild(tcPr, "w:tcW");
      const rawW = (tcW?.attrs["w:w"] ?? "").trim();
      const wType = (tcW?.attrs["w:type"] ?? "").toLowerCase();
      let spanTwip = 0;
      if (wType === "dxa" || (!wType && /^\d+$/.test(rawW))) {
        spanTwip = Number(rawW);
      } else if (wType === "pct" && Number(rawW) > 0) {
        const refW = tableWidthPx ? tableWidthPx * 15 : 9360;
        spanTwip = (Number(rawW) / 5000) * refW;
      }
      if (spanTwip > 0) {
        for (let k = 0; k < span; k++) derived.push(spanTwip / span);
      }
    }
    if (derived.length > 0) gridColsTwip = derived;
  }

  const totalGridTwip = gridColsTwip.reduce((s, w) => s + w, 0);
  if (!tableWidthPx && totalGridTwip > 0 && !tableWidthPct) {
    tableWidthPx = Math.round(twipToPx(totalGridTwip));
  }

  // Build row grid matrix for vMerge rowspan resolution & border checks
  const totalRows = rowNodes.length;
  const repeatHeader = Boolean(
    getChild(getChild(rowNodes[0], "w:trPr"), "w:tblHeader")
  );

  interface CellMeta {
    tc: XmlNode;
    gridColStart: number;
    colspan: number;
    rowspan: number;
    skip: boolean;
    tcBorders: ParsedTableBorders;
  }

  const matrix: CellMeta[][] = [];
  for (let r = 0; r < totalRows; r++) {
    const tr = rowNodes[r];
    const tcs = getChildren(tr, "w:tc");
    let gridCursor = 0;
    const rowMeta: CellMeta[] = [];

    for (const tc of tcs) {
      const tcPr = getChild(tc, "w:tcPr");
      const span = Math.max(
        1,
        Number(getChild(tcPr, "w:gridSpan")?.attrs["w:val"] ?? "1") || 1
      );
      const vm = getVMergeType(tcPr);
      const tcBorders = parseTableBordersNode(getChild(tcPr, "w:tcBorders"));
      rowMeta.push({
        tc,
        gridColStart: gridCursor,
        colspan: span,
        rowspan: 1,
        skip: vm === "continue",
        tcBorders,
      });
      gridCursor += span;
    }
    matrix.push(rowMeta);
  }

  // Resolve rowspan values for vMerge="restart"
  for (let r = 0; r < totalRows; r++) {
    for (const meta of matrix[r]) {
      if (meta.skip) continue;
      let span = 1;
      for (let nr = r + 1; nr < totalRows; nr++) {
        const below = matrix[nr].find(
          (m) => m.gridColStart === meta.gridColStart && m.skip
        );
        if (!below) break;
        span += 1;
      }
      meta.rowspan = span;
    }
  }

  // Decide table-level borderless state accurately:
  // If ALL cells explicitly set all 4 sides to none/nil, OR table effective borders
  // have zero visible sides, mark table borderless. Individual cells that explicitly
  // override a side to visible still receive data-border-sides.
  let totalNonSkippedCells = 0;
  let cellsAllHidden = 0;
  for (const row of matrix) {
    for (const meta of row) {
      if (meta.skip) continue;
      totalNonSkippedCells += 1;
      const b = meta.tcBorders;
      if (
        b.explicit &&
        b.top === "none" &&
        b.bottom === "none" &&
        b.left === "none" &&
        b.right === "none"
      ) {
        cellsAllHidden += 1;
      }
    }
  }

  const allCellsExplicitlyNone =
    totalNonSkippedCells > 0 && cellsAllHidden === totalNonSkippedCells;
  const tableHasVisibleBorder =
    !allCellsExplicitlyNone && hasAnyVisibleTableBorder(effectiveBorders);
  const isBorderless = !tableHasVisibleBorder;

  const rowsHtml: string[] = [];

  for (let r = 0; r < totalRows; r++) {
    const rowMeta = matrix[r];
    const cellsHtml: string[] = [];

    for (const meta of rowMeta) {
      if (meta.skip) continue;
      const { tc, gridColStart, colspan, rowspan, tcBorders } = meta;
      const tcPr = getChild(tc, "w:tcPr");

      // Column widths: both exact colwidth px (for ProseMirror TableView) and %
      const colWidthsPx: number[] = [];
      let widthPct: number | null = null;
      if (totalGridTwip > 0 && gridColStart < gridColsTwip.length) {
        let spanTwip = 0;
        for (let k = 0; k < colspan && gridColStart + k < gridColsTwip.length; k++) {
          const cwTwip = gridColsTwip[gridColStart + k];
          colWidthsPx.push(Math.max(24, Math.round(twipToPx(cwTwip))));
          spanTwip += cwTwip;
        }
        if (spanTwip > 0) {
          widthPct = Math.round((spanTwip / totalGridTwip) * 1000) / 10;
        }
      } else {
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
        } else if (wType === "dxa" && Number(rawW) > 0) {
          const px = Math.max(24, Math.round(twipToPx(Number(rawW))));
          colWidthsPx.push(px);
        }
      }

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

      const vAlignRaw = (
        getChild(tcPr, "w:vAlign")?.attrs["w:val"] ?? ""
      ).toLowerCase();
      if (vAlignRaw === "center") cellStyles.push("vertical-align: middle");
      else if (vAlignRaw === "bottom") cellStyles.push("vertical-align: bottom");
      else if (vAlignRaw === "top") cellStyles.push("vertical-align: top");

      const tcMar = parseCellMarginsNode(getChild(tcPr, "w:tcMar"));
      if (tcMar) {
        const ptTop = tcMar.top ?? effectiveCellMar.top;
        const ptBottom = tcMar.bottom ?? effectiveCellMar.bottom;
        const ptLeft = tcMar.left ?? effectiveCellMar.left;
        const ptRight = tcMar.right ?? effectiveCellMar.right;
        if (
          ptTop !== undefined ||
          ptBottom !== undefined ||
          ptLeft !== undefined ||
          ptRight !== undefined
        ) {
          cellStyles.push(
            `padding: ${ptTop ?? 0}px ${ptRight ?? 0}px ${ptBottom ?? 0}px ${ptLeft ?? 0}px`
          );
        }
      }

      // Per-cell border overrides
      const sideOverrides: CellSideBorders = {};
      if (tcBorders.explicit) {
        if (isBorderless) {
          // Only emit explicitly visible sides on a borderless table
          if (tcBorders.top && tcBorders.top !== "none") {
            sideOverrides.top = tcBorders.top;
          }
          if (tcBorders.right && tcBorders.right !== "none") {
            sideOverrides.right = tcBorders.right;
          }
          if (tcBorders.bottom && tcBorders.bottom !== "none") {
            sideOverrides.bottom = tcBorders.bottom;
          }
          if (tcBorders.left && tcBorders.left !== "none") {
            sideOverrides.left = tcBorders.left;
          }
        } else {
          if (tcBorders.top) sideOverrides.top = tcBorders.top;
          if (tcBorders.right) sideOverrides.right = tcBorders.right;
          if (tcBorders.bottom) sideOverrides.bottom = tcBorders.bottom;
          if (tcBorders.left) sideOverrides.left = tcBorders.left;
        }
      }

      const attrs: string[] = [];
      if (colspan > 1) attrs.push(`colspan="${colspan}"`);
      if (rowspan > 1) attrs.push(`rowspan="${rowspan}"`);
      if (colWidthsPx.length > 0) {
        attrs.push(`colwidth="${colWidthsPx.join(",")}"`);
      }
      if (Object.keys(sideOverrides).length > 0) {
        attrs.push(`data-border-sides='${JSON.stringify(sideOverrides)}'`);
        if (sideOverrides.top) cellStyles.push(`border-top: ${sideOverrides.top}`);
        if (sideOverrides.right) cellStyles.push(`border-right: ${sideOverrides.right}`);
        if (sideOverrides.bottom) cellStyles.push(`border-bottom: ${sideOverrides.bottom}`);
        if (sideOverrides.left) cellStyles.push(`border-left: ${sideOverrides.left}`);
      }
      if (cellStyles.length > 0) {
        attrs.push(`style="${cellStyles.join("; ")}"`);
      }

      const cellBlocks = renderBlockSequence(tc.children, ctx, true);
      cellsHtml.push(
        `<td${attrs.length > 0 ? " " + attrs.join(" ") : ""}>${cellBlocks || "<p><br></p>"}</td>`
      );
    }

    rowsHtml.push(`<tr>${cellsHtml.join("")}</tr>`);
  }

  const tblJc = mapJcToAlign(getChild(tblPr, "w:jc")?.attrs["w:val"]);
  const tableAlign =
    tblJc === "center" || tblJc === "right" ? tblJc : "left";

  const tableAttrs: string[] = [];
  const tableStyles: string[] = [];
  if (isBorderless) tableAttrs.push('data-layout="borderless"');
  if (repeatHeader) tableAttrs.push('data-repeat-header="true"');
  if (tableAlign !== "left") {
    tableAttrs.push(`data-table-align="${tableAlign}"`);
  }
  if (tableWidthPx && tableWidthPx > 0) {
    tableAttrs.push(`data-table-width-px="${tableWidthPx}"`);
    tableStyles.push(`width: ${tableWidthPx}px`);
  } else if (tableWidthPct && tableWidthPct > 0 && tableWidthPct !== 100) {
    tableAttrs.push(`data-table-width="${tableWidthPct}"`);
    tableStyles.push(`width: ${tableWidthPct}%`);
  }
  if (effectiveTblIndPx !== 0) {
    tableAttrs.push(`data-table-indent-px="${effectiveTblIndPx}"`);
    tableStyles.push(`margin-left: ${effectiveTblIndPx}px`);
  } else if (tableAlign === "center") {
    tableStyles.push("margin-left: auto; margin-right: auto");
  } else if (tableAlign === "right") {
    tableStyles.push("margin-left: auto; margin-right: 0px");
  }

  const padV = effectiveCellMar.top ?? effectiveCellMar.bottom;
  const padH = effectiveCellMar.left ?? effectiveCellMar.right;
  if (padV !== undefined) {
    tableAttrs.push(`data-cell-pad-v="${padV}"`);
    tableStyles.push(`--vn-cell-pad-v: ${padV}px`);
  }
  if (padH !== undefined) {
    tableAttrs.push(`data-cell-pad-h="${padH}"`);
    tableStyles.push(`--vn-cell-pad-h: ${padH}px`);
  }
  if (tableStyles.length > 0) {
    tableAttrs.push(`style="${tableStyles.join("; ")}"`);
  }

  return `<table${tableAttrs.length > 0 ? " " + tableAttrs.join(" ") : ""}><tbody>${rowsHtml.join("")}</tbody></table>`;
}

function renderBlockSequence(
  nodes: XmlNode[],
  ctx: ImportContext,
  inTableCell = false
): string {
  const parts: string[] = [];
  let activeListTag: "ul" | "ol" | null = null;
  let activeNumId: string | null = null;
  let activeListStart = 1;
  let listItems: string[] = [];

  const flushList = () => {
    if (activeListTag && listItems.length > 0) {
      const startAttr =
        activeListTag === "ol" && activeListStart > 1
          ? ` start="${activeListStart}"`
          : "";
      parts.push(
        `<${activeListTag}${startAttr}>${listItems.map((item) => `<li>${item}</li>`).join("")}</${activeListTag}>`
      );
    }
    activeListTag = null;
    activeNumId = null;
    activeListStart = 1;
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
          const prevCount = ctx.listCounters.get(rendered.numId) ?? 0;
          activeListStart = prevCount + 1;
          listItems.push(rendered.html);
        }
        ctx.listCounters.set(
          rendered.numId,
          (ctx.listCounters.get(rendered.numId) ?? 0) + 1
        );
        if (rendered.afterBlocks.length > 0) {
          flushList();
          parts.push(...rendered.afterBlocks);
        }
      } else {
        flushList();
        parts.push(rendered.html);
        if (rendered.afterBlocks.length > 0) {
          parts.push(...rendered.afterBlocks);
        }
      }
    } else if (node.tag === "w:tbl") {
      flushList();
      const tableHtml = renderTableHtml(node, ctx);
      if (tableHtml) parts.push(tableHtml);
    } else if (node.tag === "w:sdt") {
      const sdtContent = getChild(node, "w:sdtContent");
      if (sdtContent) {
        flushList();
        parts.push(renderBlockSequence(sdtContent.children, ctx, inTableCell));
      }
    }
  }

  flushList();
  return parts.join("\n");
}

/* -------------------------------------------------------------------------- */
/* Section / Page Setup extraction (<w:sectPr>)                               */
/* -------------------------------------------------------------------------- */

function findSectionProperties(body: XmlNode): XmlNode | undefined {
  const direct = getChild(body, "w:sectPr");
  if (direct) return direct;
  const paragraphs = getChildren(body, "w:p");
  for (let i = paragraphs.length - 1; i >= 0; i--) {
    const sectPr = getChild(getChild(paragraphs[i], "w:pPr"), "w:sectPr");
    if (sectPr) return sectPr;
  }
  return undefined;
}

function clampMarginMm(mm: number): number {
  return Math.max(0, Math.min(100, Math.round(mm * 10) / 10));
}

function extractMargins(sectPr: XmlNode | undefined): PageMarginsMm | undefined {
  const pgMar = getChild(sectPr, "w:pgMar");
  if (!pgMar) return undefined;

  const readSide = (keys: string[]): number | undefined => {
    for (const k of keys) {
      if (pgMar.attrs[k] !== undefined) {
        const val = Number(pgMar.attrs[k]);
        if (Number.isFinite(val)) return clampMarginMm(twipToMm(val));
      }
    }
    return undefined;
  };

  const top = readSide(["w:top"]);
  const bottom = readSide(["w:bottom"]);
  const left = readSide(["w:left", "w:start"]);
  const right = readSide(["w:right", "w:end"]);
  const header = readSide(["w:header"]);
  const footer = readSide(["w:footer"]);

  if (
    top === undefined &&
    bottom === undefined &&
    left === undefined &&
    right === undefined
  ) {
    return undefined;
  }

  return {
    top: top ?? 25.4,
    bottom: bottom ?? 25.4,
    left: left ?? 25.4,
    right: right ?? 25.4,
    ...(header !== undefined ? { header } : {}),
    ...(footer !== undefined ? { footer } : {}),
  };
}

function extractSectionConfig(body: XmlNode): {
  margins?: PageMarginsMm;
  configPartial: Partial<DocxDocumentConfig>;
  sectPr?: XmlNode;
} {
  const sectPr = findSectionProperties(body);
  if (!sectPr) return { configPartial: {} };
  const configPartial: Partial<DocxDocumentConfig> = {};

  const pgSz = getChild(sectPr, "w:pgSz");
  if (pgSz) {
    const orient = (pgSz.attrs["w:orient"] ?? "").toLowerCase();
    const w = Number(pgSz.attrs["w:w"]);
    const h = Number(pgSz.attrs["w:h"]);
    const isLandscape =
      orient === "landscape" ||
      (Number.isFinite(w) && Number.isFinite(h) && w > h);
    configPartial.orientation = isLandscape ? "landscape" : "portrait";

    if (Number.isFinite(w) && Number.isFinite(h) && w > 0 && h > 0) {
      const minMm = twipToMm(Math.min(w, h));
      const maxMm = twipToMm(Math.max(w, h));
      if (Math.abs(minMm - 210) <= 4 && Math.abs(maxMm - 297) <= 4) {
        configPartial.paperSize = "A4";
      } else if (Math.abs(minMm - 148) <= 4 && Math.abs(maxMm - 210) <= 4) {
        configPartial.paperSize = "A5";
      } else if (Math.abs(minMm - 215.9) <= 4 && Math.abs(maxMm - 279.4) <= 4) {
        configPartial.paperSize = "Letter";
      } else {
        configPartial.paperSize = "A4";
        configPartial.customPaperMm = { width: minMm, height: maxMm };
      }
    }
  }

  const colsEl = getChild(sectPr, "w:cols");
  const numCols = Number(colsEl?.attrs["w:num"] ?? "1");
  if (numCols === 2 || numCols === 3) configPartial.columns = numCols;

  if (getChild(sectPr, "w:titlePg")) {
    configPartial.differentFirstPage = true;
  }

  const margins = extractMargins(sectPr);
  if (margins) configPartial.margins = margins;
  return { margins, configPartial, sectPr };
}

async function extractHeaderFooterText(
  zip: JSZip,
  sectPr: XmlNode | undefined,
  rels: Map<string, string>,
  tagName: "w:headerReference" | "w:footerReference"
): Promise<{ text: string; hasPageField: boolean }> {
  if (!sectPr) return { text: "", hasPageField: false };
  const refs = getChildren(sectPr, tagName);
  const chosen =
    refs.find((r) => (r.attrs["w:type"] ?? "default") === "default") ?? refs[0];
  const rId = chosen?.attrs["r:id"];
  if (!rId) return { text: "", hasPageField: false };
  const target = rels.get(rId);
  if (!target) return { text: "", hasPageField: false };
  const normalized = target.startsWith("/")
    ? target.slice(1)
    : target.startsWith("word/")
      ? target
      : `word/${target}`;
  const xml = await zip.file(normalized)?.async("string");
  if (!xml) return { text: "", hasPageField: false };
  const hasPageField = /\bPAGE\b/i.test(xml);
  const doc = parseXml(xml);
  const text = collectNodeText(doc).replace(/\s+/g, " ").trim();
  return { text, hasPageField };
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

  const [stylesXml, numberingXml, relsXml, settingsXml] = await Promise.all([
    zip.file("word/styles.xml")?.async("string"),
    zip.file("word/numbering.xml")?.async("string"),
    zip.file("word/_rels/document.xml.rels")?.async("string"),
    zip.file("word/settings.xml")?.async("string"),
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

  const parsedStyles = parseStylesXml(stylesXml);
  const ctx: ImportContext = {
    styles: parsedStyles,
    numbering: parseNumberingXml(numberingXml),
    mediaDataUrls,
    defaultTabStopCm: parseDefaultTabStopCm(settingsXml),
    listCounters: new Map(),
  };

  const html = renderBlockSequence(body.children, ctx).trim() || "<p></p>";
  const { margins, configPartial, sectPr } = extractSectionConfig(body);

  // Extract resolved document default font/size if available
  const defaultRun = resolveStyleChain(parsedStyles, undefined, "paragraph").run;
  if (defaultRun.fontFamily) configPartial.defaultFont = defaultRun.fontFamily;
  if (defaultRun.fontSizePt) configPartial.defaultFontSizePt = defaultRun.fontSizePt;

  const [hdr, ftr] = await Promise.all([
    extractHeaderFooterText(zip, sectPr, rels, "w:headerReference"),
    extractHeaderFooterText(zip, sectPr, rels, "w:footerReference"),
  ]);
  if (hdr.text) configPartial.headerText = hdr.text;
  if (ftr.text) configPartial.footerText = ftr.text;
  if (hdr.hasPageField) {
    configPartial.pageNumberEnabled = true;
    configPartial.pageNumberPosition = "top";
  } else if (ftr.hasPageField) {
    configPartial.pageNumberEnabled = true;
    configPartial.pageNumberPosition = "bottom";
  }

  return { html, margins, configPartial };
}
