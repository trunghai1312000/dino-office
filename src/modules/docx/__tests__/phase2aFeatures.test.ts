import { describe, expect, it } from "vitest";
import {
  DOCX_THEMES,
  DOCX_THEME_COLORS,
  DOCX_THEME_FONTS,
  OFFLINE_SVG_ICONS,
  buildThemeCssVars,
  formatVietnameseDateTime,
  iconToDataUrl,
} from "@/modules/docx/features/designPresets";
import { DEFAULT_DOCX_CONFIG } from "@/modules/docx/types";
import {
  extractPreviewSnippet,
  toDocumentTemplate,
} from "@/services/userTemplatesStore";

describe("Phase 2A — Custom User Templates", () => {
  it("extracts readable preview snippet from HTML content", () => {
    const html = `<h1>Báo cáo tuần 51</h1><p>Tiến độ &amp; kế hoạch <strong>tuần tới</strong>.</p>`;
    const snippet = extractPreviewSnippet(html);
    expect(snippet).toContain("Báo cáo tuần 51");
    expect(snippet).toContain("Tiến độ & kế hoạch tuần tới.");
    expect(snippet).not.toContain("<h1>");
  });

  it("maps UserTemplate cleanly to DocumentTemplate without hardcoded NĐ30", () => {
    const tpl = toDocumentTemplate({
      id: "tpl-1",
      name: "Báo cáo tuần",
      category: "Báo cáo",
      description: "Mẫu dùng hằng tuần",
      moduleType: "docx",
      htmlContent: "<p>Nội dung</p>",
      previewSnippet: "Nội dung",
      createdAt: "2026-12-21T00:00:00.000Z",
      updatedAt: "2026-12-21T00:00:00.000Z",
    });
    expect(tpl.title).toBe("Báo cáo tuần");
    expect(tpl.isBuiltin).toBe(false);
    expect(tpl.standardBadge).toBe("Mẫu của tôi");
    expect(tpl.htmlContent).toBe("<p>Nội dung</p>");
  });
});

describe("Phase 2A — Design Presets, Date/Time & Offline Icons", () => {
  it("provides themes, colors, fonts, and CSS variable mapping", () => {
    expect(DOCX_THEMES.length).toBeGreaterThanOrEqual(8);
    expect(DOCX_THEME_COLORS.length).toBeGreaterThanOrEqual(8);
    expect(DOCX_THEME_FONTS.length).toBeGreaterThanOrEqual(8);

    const vars = buildThemeCssVars({
      ...DEFAULT_DOCX_CONFIG,
      themeId: DOCX_THEMES[0]!.id,
      styleSetId: "formal",
      paragraphSpacingPreset: "relaxed",
    });
    expect(vars["--vn-doc-accent"]).toMatch(/^#[0-9A-Fa-f]{6}$/);
    expect(vars["--vn-doc-heading-transform"]).toBe("uppercase");
    expect(vars["--vn-doc-line-height"]).toBe("1.5");
  });

  it("formats Vietnamese and ISO date/time strings cleanly", () => {
    const sample = new Date(2026, 11, 21, 10, 5); // Mon, Dec 21, 2026 10:05
    expect(formatVietnameseDateTime(sample, "vi-short")).toBe("21/12/2026");
    expect(formatVietnameseDateTime(sample, "vi-long")).toBe("Ngày 21 tháng 12 năm 2026");
    expect(formatVietnameseDateTime(sample, "vi-weekday")).toBe("Thứ Hai, ngày 21/12/2026");
    expect(formatVietnameseDateTime(sample, "iso-date")).toBe("2026-12-21");
    expect(formatVietnameseDateTime(sample, "vi-time-12")).toBe("10:05 SA");
  });

  it("bundles 36 offline SVG icons as valid data URLs", () => {
    expect(OFFLINE_SVG_ICONS.length).toBe(36);
    const url = iconToDataUrl(OFFLINE_SVG_ICONS[0]!.path, "#2563EB", 32);
    expect(url.startsWith("data:image/svg+xml;charset=utf-8,")).toBe(true);
    expect(decodeURIComponent(url)).toContain('stroke="#2563EB"');
  });
});
