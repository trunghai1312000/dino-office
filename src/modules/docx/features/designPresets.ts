/// Phase 2A DOCX Design presets, Visual Style Gallery definitions, Vietnamese
/// Date/Time formatters, Drop Cap helper, and 36 offline SVG icons.
/// Uses `OFFICE_THEMES`, `OFFICE_THEME_COLORS`, `OFFICE_THEME_FONTS` from
/// `src/engines/docx-engine/office-themes-data.ts` (Apache-2.0, zero AI).

import {
  OFFICE_THEMES,
  OFFICE_THEME_COLORS,
  OFFICE_THEME_FONTS,
} from "@/engines/docx-engine/office-themes-data";
import type {
  DocxDocumentConfig,
  ParagraphSpacingPreset,
} from "@/modules/docx/types";

export const DOCX_THEMES = OFFICE_THEMES.slice(0, 12);
export const DOCX_THEME_COLORS = OFFICE_THEME_COLORS.slice(0, 12);
export const DOCX_THEME_FONTS = OFFICE_THEME_FONTS.slice(0, 12);

export interface StyleSetPreset {
  id: string;
  label: string;
  description: string;
  headingWeight: string;
  headingTransform: "none" | "uppercase";
  headingTracking: string;
  lineHeight: string;
  spaceAfter: string;
}

export const STYLE_SET_PRESETS: readonly StyleSetPreset[] = [
  {
    id: "default",
    label: "Mặc định",
    description: "Cân đối, dễ đọc cho mọi báo cáo",
    headingWeight: "700",
    headingTransform: "none",
    headingTracking: "normal",
    lineHeight: "1.3",
    spaceAfter: "6pt",
  },
  {
    id: "modern",
    label: "Hiện đại",
    description: "Tiêu đề thoáng, khoảng cách gọn gàng",
    headingWeight: "600",
    headingTransform: "none",
    headingTracking: "-0.01em",
    lineHeight: "1.35",
    spaceAfter: "8pt",
  },
  {
    id: "formal",
    label: "Trang trọng",
    description: "Tiêu đề chữ hoa rõ ràng, chuẩn mực",
    headingWeight: "700",
    headingTransform: "uppercase",
    headingTracking: "0.04em",
    lineHeight: "1.25",
    spaceAfter: "6pt",
  },
  {
    id: "elegant",
    label: "Thanh lịch",
    description: "Giãn dòng rộng, nhẹ nhàng, tinh tế",
    headingWeight: "500",
    headingTransform: "none",
    headingTracking: "0.02em",
    lineHeight: "1.5",
    spaceAfter: "8pt",
  },
  {
    id: "minimal",
    label: "Tối giản",
    description: "Siết gọn mật độ chữ, tiết kiệm trang",
    headingWeight: "700",
    headingTransform: "none",
    headingTracking: "normal",
    lineHeight: "1.15",
    spaceAfter: "3pt",
  },
  {
    id: "classic",
    label: "Cổ điển",
    description: "Phong cách tài liệu in ấn truyền thống",
    headingWeight: "700",
    headingTransform: "none",
    headingTracking: "0.01em",
    lineHeight: "1.4",
    spaceAfter: "7pt",
  },
];

export const PARAGRAPH_SPACING_PRESETS: readonly {
  id: ParagraphSpacingPreset;
  label: string;
  lineHeight: string;
  spaceAfter: string;
}[] = [
  { id: "default", label: "Mặc định", lineHeight: "1.25", spaceAfter: "4pt" },
  { id: "none", label: "Không giãn cách", lineHeight: "1.0", spaceAfter: "0pt" },
  { id: "compact", label: "Chặt (Compact)", lineHeight: "1.05", spaceAfter: "2pt" },
  { id: "tight", label: "Gọn (Tight)", lineHeight: "1.15", spaceAfter: "4pt" },
  { id: "open", label: "Thoáng (Open)", lineHeight: "1.35", spaceAfter: "8pt" },
  { id: "relaxed", label: "Rộng (Relaxed)", lineHeight: "1.5", spaceAfter: "10pt" },
  { id: "double", label: "Cách đôi (Double)", lineHeight: "2.0", spaceAfter: "12pt" },
];

export const WATERMARK_PRESETS = [
  "BẢN NHÁP",
  "MẬT",
  "NỘI BỘ",
  "KHÔNG SAO CHÉP",
  "MẪU THAM KHẢO",
] as const;

export const PAGE_COLOR_SWATCHES: readonly { hex: string; label: string }[] = [
  { hex: "#FFFFFF", label: "Trắng" },
  { hex: "#F8FAFC", label: "Xám nhạt" },
  { hex: "#FEFCE8", label: "Kem ấm" },
  { hex: "#FFFBEB", label: "Vàng nhạt" },
  { hex: "#EFF6FF", label: "Xanh dương nhạt" },
  { hex: "#F0FDF4", label: "Xanh lá nhạt" },
  { hex: "#FFF1F2", label: "Hồng nhạt" },
  { hex: "#F1F5F9", label: "Xanh đá" },
];

export interface VisualStyleGalleryItem {
  id: string;
  label: string;
  sample: string;
  previewStyle: React.CSSProperties;
}

export const VISUAL_STYLE_GALLERY_ITEMS: readonly VisualStyleGalleryItem[] = [
  {
    id: "normal",
    label: "Bình thường",
    sample: "AaBbCc",
    previewStyle: { fontSize: "12px", fontWeight: 400, color: "#0f172a" },
  },
  {
    id: "no-spacing",
    label: "Không giãn",
    sample: "AaBbCc",
    previewStyle: { fontSize: "12px", fontWeight: 400, lineHeight: 1, color: "#334155" },
  },
  {
    id: "h1",
    label: "Tiêu đề 1",
    sample: "AaBbCc",
    previewStyle: { fontSize: "14px", fontWeight: 700, color: "var(--vn-doc-accent, #156082)" },
  },
  {
    id: "h2",
    label: "Tiêu đề 2",
    sample: "AaBbCc",
    previewStyle: { fontSize: "13px", fontWeight: 600, color: "var(--vn-doc-accent, #156082)" },
  },
  {
    id: "h3",
    label: "Tiêu đề 3",
    sample: "AaBbCc",
    previewStyle: { fontSize: "12px", fontWeight: 600, color: "#334155" },
  },
  {
    id: "title",
    label: "Đầu đề",
    sample: "AaBb",
    previewStyle: { fontSize: "15px", fontWeight: 700, letterSpacing: "-0.02em", color: "#0f172a" },
  },
  {
    id: "quote",
    label: "Trích dẫn",
    sample: "AaBbCc",
    previewStyle: { fontSize: "12px", fontStyle: "italic", color: "#475569" },
  },
];

export function buildThemeCssVars(config: DocxDocumentConfig): Record<string, string> {
  const theme = DOCX_THEMES.find((t) => t.id === config.themeId) ?? DOCX_THEMES[0];
  const colorScheme =
    DOCX_THEME_COLORS.find((c) => c.id === config.themeColorId)?.colors ?? theme?.colors;
  const fontScheme =
    DOCX_THEME_FONTS.find((f) => f.id === config.themeFontId)?.fonts ?? theme?.fonts;
  const styleSet =
    STYLE_SET_PRESETS.find((s) => s.id === config.styleSetId) ?? STYLE_SET_PRESETS[0]!;
  const spacing =
    PARAGRAPH_SPACING_PRESETS.find((p) => p.id === config.paragraphSpacingPreset) ??
    PARAGRAPH_SPACING_PRESETS[0]!;

  const lineHeight =
    config.paragraphSpacingPreset && config.paragraphSpacingPreset !== "default"
      ? spacing.lineHeight
      : styleSet.lineHeight;
  const spaceAfter =
    config.paragraphSpacingPreset && config.paragraphSpacingPreset !== "default"
      ? spacing.spaceAfter
      : styleSet.spaceAfter;

  const headingFont = fontScheme?.major
    ? `"${fontScheme.major}", "Times New Roman", "Be Vietnam Pro", serif`
    : `"Times New Roman", "Be Vietnam Pro", serif`;
  const bodyFont = fontScheme?.minor
    ? `"${fontScheme.minor}", "Times New Roman", "Be Vietnam Pro", serif`
    : `"Times New Roman", "Be Vietnam Pro", serif`;

  return {
    "--vn-doc-heading-font": headingFont,
    "--vn-doc-body-font": bodyFont,
    "--vn-doc-accent": `#${colorScheme?.accent1 ?? "156082"}`,
    "--vn-doc-accent-2": `#${colorScheme?.accent2 ?? "E97132"}`,
    "--vn-doc-heading-weight": styleSet.headingWeight,
    "--vn-doc-heading-transform": styleSet.headingTransform,
    "--vn-doc-heading-tracking": styleSet.headingTracking,
    "--vn-doc-line-height": lineHeight,
    "--vn-doc-space-after": spaceAfter,
  };
}

/* ------------------------ Vietnamese Date & Time -------------------------- */

const VI_WEEKDAYS = [
  "Chủ Nhật",
  "Thứ Hai",
  "Thứ Ba",
  "Thứ Tư",
  "Thứ Năm",
  "Thứ Sáu",
  "Thứ Bảy",
];

const EN_MONTHS = [
  "January",
  "February",
  "March",
  "April",
  "May",
  "June",
  "July",
  "August",
  "September",
  "October",
  "November",
  "December",
];

const pad2 = (n: number) => String(n).padStart(2, "0");

export const DATE_TIME_FORMAT_IDS = [
  "vi-short",
  "vi-long",
  "vi-weekday",
  "vi-datetime",
  "vi-time-24",
  "vi-time-12",
  "iso-date",
  "en-long",
] as const;

export type DateTimeFormatId = (typeof DATE_TIME_FORMAT_IDS)[number];

export function formatVietnameseDateTime(date: Date, formatId: DateTimeFormatId): string {
  const d = pad2(date.getDate());
  const m = pad2(date.getMonth() + 1);
  const y = date.getFullYear();
  const hh = pad2(date.getHours());
  const mm = pad2(date.getMinutes());
  const wd = VI_WEEKDAYS[date.getDay()]!;
  const h12 = date.getHours() % 12 || 12;
  const period = date.getHours() < 12 ? "SA" : "CH";

  switch (formatId) {
    case "vi-short":
      return `${d}/${m}/${y}`;
    case "vi-long":
      return `Ngày ${d} tháng ${m} năm ${y}`;
    case "vi-weekday":
      return `${wd}, ngày ${d}/${m}/${y}`;
    case "vi-datetime":
      return `${d}/${m}/${y} ${hh}:${mm}`;
    case "vi-time-24":
      return `${hh}:${mm}`;
    case "vi-time-12":
      return `${pad2(h12)}:${mm} ${period}`;
    case "iso-date":
      return `${y}-${m}-${d}`;
    case "en-long":
      return `${EN_MONTHS[date.getMonth()]} ${date.getDate()}, ${y}`;
  }
}

/* ----------------------------- Offline Icons ------------------------------ */

export interface OfflineIconDef {
  readonly id: string;
  readonly label: string;
  readonly category: "Văn phòng" | "Đánh dấu" | "Mũi tên" | "Giao tiếp" | "Thời gian" | "Biểu đồ";
  readonly path: string; // SVG inner markup in 24×24 viewBox
}

export const OFFLINE_SVG_ICONS: readonly OfflineIconDef[] = [
  // Văn phòng
  { id: "file", label: "Tài liệu", category: "Văn phòng", path: '<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/>' },
  { id: "folder", label: "Thư mục", category: "Văn phòng", path: '<path d="M22 19a2 2 0 0 1-2 2H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h5l2 3h9a2 2 0 0 1 2 2z"/>' },
  { id: "briefcase", label: "Cặp công tác", category: "Văn phòng", path: '<rect x="2" y="7" width="20" height="14" rx="2"/><path d="M16 21V5a2 2 0 0 0-2-2h-4a2 2 0 0 0-2 2v16"/>' },
  { id: "printer", label: "Máy in", category: "Văn phòng", path: '<polyline points="6 9 6 2 18 2 18 9"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect x="6" y="14" width="12" height="8"/>' },
  { id: "pin", label: "Ghim", category: "Văn phòng", path: '<path d="M12 17v5"/><path d="M9 10.76a2 2 0 0 1-1.11 1.79l-1.78.9A2 2 0 0 0 5 15.24V16h14v-.76a2 2 0 0 0-1.11-1.79l-1.78-.9A2 2 0 0 1 15 10.76V7h1V2H8v5h1z"/>' },
  { id: "clip", label: "Kẹp giấy", category: "Văn phòng", path: '<path d="M21.44 11.05l-9.19 9.19a6 6 0 0 1-8.49-8.49l9.19-9.19a4 4 0 0 1 5.66 5.66l-9.2 9.19a2 2 0 0 1-2.83-2.83l8.49-8.48"/>' },
  // Đánh dấu
  { id: "check", label: "Hoàn thành", category: "Đánh dấu", path: '<circle cx="12" cy="12" r="10"/><polyline points="9 12 11 14 15 10"/>' },
  { id: "star", label: "Ngôi sao", category: "Đánh dấu", path: '<polygon points="12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2"/>' },
  { id: "alert", label: "Cảnh báo", category: "Đánh dấu", path: '<path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"/><line x1="12" y1="9" x2="12" y2="13"/><line x1="12" y1="17" x2="12.01" y2="17"/>' },
  { id: "info", label: "Thông tin", category: "Đánh dấu", path: '<circle cx="12" cy="12" r="10"/><line x1="12" y1="16" x2="12" y2="12"/><line x1="12" y1="8" x2="12.01" y2="8"/>' },
  { id: "flag", label: "Cờ đánh dấu", category: "Đánh dấu", path: '<path d="M4 15s1-1 4-1 5 2 8 2 4-1 4-1V3s-1 1-4 1-5-2-8-2-4 1-4 1z"/><line x1="4" y1="22" x2="4" y2="15"/>' },
  { id: "shield", label: "Bảo mật", category: "Đánh dấu", path: '<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/>' },
  // Mũi tên
  { id: "arrow-r", label: "Sang phải", category: "Mũi tên", path: '<line x1="5" y1="12" x2="19" y2="12"/><polyline points="12 5 19 12 12 19"/>' },
  { id: "arrow-l", label: "Sang trái", category: "Mũi tên", path: '<line x1="19" y1="12" x2="5" y2="12"/><polyline points="12 19 5 12 12 5"/>' },
  { id: "arrow-u", label: "Lên trên", category: "Mũi tên", path: '<line x1="12" y1="19" x2="12" y2="5"/><polyline points="5 12 12 5 19 12"/>' },
  { id: "arrow-d", label: "Xuống dưới", category: "Mũi tên", path: '<line x1="12" y1="5" x2="12" y2="19"/><polyline points="19 12 12 19 5 12"/>' },
  { id: "refresh", label: "Vòng lặp", category: "Mũi tên", path: '<polyline points="23 4 23 10 17 10"/><path d="M20.49 15a9 9 0 1 1-2.12-9.36L23 10"/>' },
  { id: "target", label: "Mục tiêu", category: "Mũi tên", path: '<circle cx="12" cy="12" r="10"/><circle cx="12" cy="12" r="6"/><circle cx="12" cy="12" r="2"/>' },
  // Giao tiếp
  { id: "mail", label: "Thư", category: "Giao tiếp", path: '<rect x="2" y="4" width="20" height="16" rx="2"/><polyline points="22 6 12 13 2 6"/>' },
  { id: "phone", label: "Điện thoại", category: "Giao tiếp", path: '<path d="M22 16.92v3a2 2 0 0 1-2.18 2 19.79 19.79 0 0 1-8.63-3.07 19.5 19.5 0 0 1-6-6 19.79 19.79 0 0 1-3.07-8.67A2 2 0 0 1 4.11 2h3a2 2 0 0 1 2 1.72"/>' },
  { id: "msg", label: "Tin nhắn", category: "Giao tiếp", path: '<path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/>' },
  { id: "users", label: "Nhóm người", category: "Giao tiếp", path: '<path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"/><circle cx="9" cy="7" r="4"/><path d="M23 21v-2a4 4 0 0 0-3-3.87"/><path d="M16 3.13a4 4 0 0 1 0 7.75"/>' },
  { id: "map-pin", label: "Địa điểm", category: "Giao tiếp", path: '<path d="M21 10c0 7-9 13-9 13s-9-6-9-13a9 9 0 0 1 18 0z"/><circle cx="12" cy="10" r="3"/>' },
  { id: "globe", label: "Mạng/Web", category: "Giao tiếp", path: '<circle cx="12" cy="12" r="10"/><line x1="2" y1="12" x2="22" y2="12"/><path d="M12 2a15.3 15.3 0 0 1 4 10 15.3 15.3 0 0 1-4 10 15.3 15.3 0 0 1-4-10 15.3 15.3 0 0 1 4-10z"/>' },
  // Thời gian
  { id: "clock", label: "Đồng hồ", category: "Thời gian", path: '<circle cx="12" cy="12" r="10"/><polyline points="12 6 12 12 16 14"/>' },
  { id: "calendar", label: "Lịch", category: "Thời gian", path: '<rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/>' },
  { id: "bell", label: "Thông báo", category: "Thời gian", path: '<path d="M18 8A6 6 0 0 0 6 8c0 7-3 9-3 9h18s-3-2-3-9"/><path d="M13.73 21a2 2 0 0 1-3.46 0"/>' },
  { id: "hourglass", label: "Tiến độ", category: "Thời gian", path: '<path d="M6 2h12v6l-6 4 6 4v6H6v-6l6-4-6-4z"/>' },
  { id: "zap", label: "Nhanh", category: "Thời gian", path: '<polygon points="13 2 3 14 12 14 11 22 21 10 12 10 13 2"/>' },
  { id: "award", label: "Thành tích", category: "Thời gian", path: '<circle cx="12" cy="8" r="7"/><polyline points="8.21 13.89 7 23 12 20 17 23 15.79 13.88"/>' },
  // Biểu đồ
  { id: "bar-chart", label: "Biểu đồ cột", category: "Biểu đồ", path: '<line x1="12" y1="20" x2="12" y2="10"/><line x1="18" y1="20" x2="18" y2="4"/><line x1="6" y1="20" x2="6" y2="16"/>' },
  { id: "trend-up", label: "Tăng trưởng", category: "Biểu đồ", path: '<polyline points="23 6 13.5 15.5 8.5 10.5 1 18"/><polyline points="17 6 23 6 23 12"/>' },
  { id: "pie-chart", label: "Tỷ trọng", category: "Biểu đồ", path: '<path d="M21.21 15.89A10 10 0 1 1 8 2.83"/><path d="M22 12A10 10 0 0 0 12 2v10z"/>' },
  { id: "layers", label: "Phân lớp", category: "Biểu đồ", path: '<polygon points="12 2 2 7 12 12 22 7 12 2"/><polyline points="2 17 12 22 22 17"/><polyline points="2 12 12 17 22 12"/>' },
  { id: "database", label: "Dữ liệu", category: "Biểu đồ", path: '<ellipse cx="12" cy="5" rx="9" ry="3"/><path d="M21 12c0 1.66-4 3-9 3s-9-1.34-9-3"/><path d="M3 5v14c0 1.66 4 3 9 3s9-1.34 9-3V5"/>' },
  { id: "lightbulb", label: "Ý tưởng", category: "Biểu đồ", path: '<path d="M9 18h6"/><path d="M10 22h4"/><path d="M12 2a7 7 0 0 0-4 12.7c.7.6 1 1.4 1 2.3h6c0-.9.3-1.7 1-2.3A7 7 0 0 0 12 2z"/>' },
];

export function iconToDataUrl(svgInner: string, color = "#2563EB", size = 32): string {
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}" viewBox="0 0 24 24" fill="none" stroke="${color}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">${svgInner}</svg>`;
  return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`;
}
