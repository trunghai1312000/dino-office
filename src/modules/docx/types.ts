export type PaperSize = "A4" | "A5" | "Letter";
export type PageOrientation = "portrait" | "landscape";
export type DocxViewMode = "print" | "wide";

export interface PageMarginsMm {
  top: number;
  bottom: number;
  left: number;
  right: number;
  header?: number;
  footer?: number;
}

export type TabStopAlign = "left" | "center" | "right";
export type TabLeader = "none" | "dot" | "underscore" | "dash";

export interface TabStopDef {
  posCm: number;
  align: TabStopAlign;
  leader: TabLeader;
}

export type CellBorderPreset =
  | "all"
  | "none"
  | "outer"
  | "horizontal"
  | "top"
  | "bottom"
  | "left"
  | "right";

export interface CellSideBorders {
  top?: string;
  right?: string;
  bottom?: string;
  left?: string;
}

export type PageNumberPosition = "top" | "bottom";
export type PageNumberAlign = "left" | "center" | "right";
export type PageNumberFormat = "number" | "page-of-total";

export type ParagraphSpacingPreset =
  | "default"
  | "none"
  | "compact"
  | "tight"
  | "open"
  | "relaxed"
  | "double";

export interface DocxWatermarkConfig {
  text: string;
  color: string;
  fontSizePt: number;
  opacity: number; // 0.05..0.6
  diagonal: boolean;
  fontFamily: string;
}

export interface DocxPageBorderConfig {
  style: "solid" | "double" | "dashed" | "dotted";
  widthPx: number;
  color: string;
  insetPx: number;
  shadow?: boolean;
}

export interface DocxDocumentConfig {
  paperSize: PaperSize;
  orientation: PageOrientation;
  margins: PageMarginsMm;
  customPaperMm?: { width: number; height: number };
  defaultFont?: string;
  defaultFontSizePt?: number;
  columns: 1 | 2 | 3;
  headerText: string;
  footerText: string;
  pageNumberEnabled: boolean;
  pageNumberPosition: PageNumberPosition;
  pageNumberAlign: PageNumberAlign;
  pageNumberFormat: PageNumberFormat;
  differentFirstPage: boolean;
  differentOddEven?: boolean;
  headerFirstText?: string;
  footerFirstText?: string;
  headerEvenText?: string;
  footerEvenText?: string;
  // Phase 2A Design properties
  themeId?: string;
  themeColorId?: string;
  themeFontId?: string;
  styleSetId?: string;
  paragraphSpacingPreset?: ParagraphSpacingPreset;
  pageColor?: string | null;
  watermark?: DocxWatermarkConfig | null;
  pageBorder?: DocxPageBorderConfig | null;
}

export interface FormatPainterSnapshot {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  fontFamily?: string | null;
  fontSize?: string | null;
  color?: string | null;
  highlight?: string | null;
  textAlign?: string | null;
  lineHeight?: string | null;
  textIndent?: string | null;
}

export const MM_TO_PX = 96 / 25.4;
export const CM_TO_PX = 96 / 2.54;
export const PT_TO_PX = 96 / 72;

export const PAPER_SIZES_MM: Record<PaperSize, { width: number; height: number; label: string }> = {
  A4: { width: 210, height: 297, label: "A4 (210 × 297 mm)" },
  A5: { width: 148, height: 210, label: "A5 (148 × 210 mm)" },
  Letter: { width: 215.9, height: 279.4, label: "Letter (216 × 279 mm)" },
};

export const DEFAULT_PAGE_MARGINS: PageMarginsMm = {
  top: 20,
  bottom: 20,
  left: 25,
  right: 20,
};

export const PAGE_MARGIN_PRESETS: Array<{
  id: string;
  label: string;
  description: string;
  margins: PageMarginsMm;
}> = [
  {
    id: "normal",
    label: "Bình thường",
    description: "Trên/Dưới/Trái/Phải: 25.4 mm",
    margins: { top: 25.4, bottom: 25.4, left: 25.4, right: 25.4 },
  },
  {
    id: "office",
    label: "Văn bản chuẩn",
    description: "20 / 20 / 25 / 20 mm",
    margins: { top: 20, bottom: 20, left: 25, right: 20 },
  },
  {
    id: "narrow",
    label: "Hẹp",
    description: "Trên/Dưới/Trái/Phải: 12.7 mm",
    margins: { top: 12.7, bottom: 12.7, left: 12.7, right: 12.7 },
  },
  {
    id: "wide",
    label: "Rộng",
    description: "25.4 / 25.4 / 50.8 / 50.8 mm",
    margins: { top: 25.4, bottom: 25.4, left: 50.8, right: 50.8 },
  },
];

export const DEFAULT_DOCX_CONFIG: DocxDocumentConfig = {
  paperSize: "A4",
  orientation: "portrait",
  margins: { ...DEFAULT_PAGE_MARGINS },
  columns: 1,
  headerText: "",
  footerText: "",
  pageNumberEnabled: false,
  pageNumberPosition: "bottom",
  pageNumberAlign: "center",
  pageNumberFormat: "number",
  differentFirstPage: true,
  differentOddEven: false,
  headerFirstText: "",
  footerFirstText: "",
  headerEvenText: "",
  footerEvenText: "",
  themeId: "office",
  styleSetId: "default",
  paragraphSpacingPreset: "default",
  pageColor: "#FFFFFF",
  watermark: null,
  pageBorder: null,
};

export function getPaperDimensionsMm(
  paperSize: PaperSize,
  orientation: PageOrientation,
  customPaperMm?: { width: number; height: number }
): { width: number; height: number } {
  const base = customPaperMm ?? PAPER_SIZES_MM[paperSize] ?? PAPER_SIZES_MM.A4;
  return orientation === "landscape"
    ? { width: base.height, height: base.width }
    : { width: base.width, height: base.height };
}

export function getPaperDimensionsPx(
  paperSize: PaperSize,
  orientation: PageOrientation,
  customPaperMm?: { width: number; height: number }
): { width: number; height: number } {
  const mm = getPaperDimensionsMm(paperSize, orientation, customPaperMm);
  return {
    width: Math.round(mm.width * MM_TO_PX),
    height: Math.round(mm.height * MM_TO_PX),
  };
}
