export type PaperSize = "A4" | "A5" | "Letter";
export type PageOrientation = "portrait" | "landscape";
export type DocxViewMode = "print" | "wide";

export interface PageMarginsMm {
  top: number;
  bottom: number;
  left: number;
  right: number;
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

export interface DocxDocumentConfig {
  paperSize: PaperSize;
  orientation: PageOrientation;
  margins: PageMarginsMm;
  columns: 1 | 2 | 3;
  headerText: string;
  footerText: string;
  pageNumberEnabled: boolean;
  pageNumberPosition: PageNumberPosition;
  pageNumberAlign: PageNumberAlign;
  pageNumberFormat: PageNumberFormat;
  differentFirstPage: boolean;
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

export const DEFAULT_ND30_MARGINS: PageMarginsMm = {
  top: 20,
  bottom: 20,
  left: 30,
  right: 20,
};

export const DEFAULT_DOCX_CONFIG: DocxDocumentConfig = {
  paperSize: "A4",
  orientation: "portrait",
  margins: { ...DEFAULT_ND30_MARGINS },
  columns: 1,
  headerText: "",
  footerText: "",
  pageNumberEnabled: false,
  pageNumberPosition: "bottom",
  pageNumberAlign: "center",
  pageNumberFormat: "number",
  differentFirstPage: true,
};

export function getPaperDimensionsMm(
  paperSize: PaperSize,
  orientation: PageOrientation
): { width: number; height: number } {
  const base = PAPER_SIZES_MM[paperSize] ?? PAPER_SIZES_MM.A4;
  return orientation === "landscape"
    ? { width: base.height, height: base.width }
    : { width: base.width, height: base.height };
}

export function getPaperDimensionsPx(
  paperSize: PaperSize,
  orientation: PageOrientation
): { width: number; height: number } {
  const mm = getPaperDimensionsMm(paperSize, orientation);
  return {
    width: Math.round(mm.width * MM_TO_PX),
    height: Math.round(mm.height * MM_TO_PX),
  };
}
