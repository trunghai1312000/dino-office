/// Offline user-managed custom template store ("Kho mẫu của tôi").
/// Users save their own reports/documents (e.g. "Báo cáo tuần") or import a
/// `.docx` file and name it themselves. Zero hardcoded NĐ30 templates.

import type { DocumentTemplate } from "@/types";

export interface UserTemplate {
  id: string;
  name: string;
  category: string;
  description: string;
  moduleType: "docx" | "xlsx";
  htmlContent?: string;
  previewSnippet: string;
  createdAt: string;
  updatedAt: string;
}

const STORAGE_KEY = "vn-office:user-templates:v1";

export function extractPreviewSnippet(htmlOrText: string, maxLen = 140): string {
  const plain = htmlOrText
    .replace(/<style[\s\S]*?<\/style>/gi, " ")
    .replace(/<script[\s\S]*?<\/script>/gi, " ")
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/(p|h[1-6]|li|tr|div)>/gi, "\n")
    .replace(/<[^>]+>/g, "")
    .replace(/&nbsp;/gi, " ")
    .replace(/&amp;/gi, "&")
    .replace(/&lt;/gi, "<")
    .replace(/&gt;/gi, ">")
    .replace(/&quot;/gi, '"')
    .replace(/[ \t]+/g, " ")
    .replace(/[ \t]+([.,;:!?])/g, "$1")
    .replace(/\n[ \t]+/g, "\n")
    .replace(/\n{3,}/g, "\n\n")
    .trim();
  if (!plain) return "Mẫu tài liệu trống";
  return plain.length > maxLen ? `${plain.slice(0, maxLen).trim()}…` : plain;
}

export function loadUserTemplates(): UserTemplate[] {
  try {
    const raw = window.localStorage.getItem(STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    if (!Array.isArray(parsed)) return [];
    return parsed.filter(
      (item): item is UserTemplate =>
        Boolean(item && typeof item.id === "string" && typeof item.name === "string")
    );
  } catch {
    return [];
  }
}

export function saveUserTemplates(list: readonly UserTemplate[]): void {
  try {
    window.localStorage.setItem(STORAGE_KEY, JSON.stringify(list));
  } catch {
    // Ignore storage quota errors gracefully
  }
}

export function addUserTemplate(input: {
  name: string;
  category?: string;
  description?: string;
  moduleType?: "docx" | "xlsx";
  htmlContent?: string;
  previewSnippet?: string;
}): UserTemplate {
  const now = new Date().toISOString();
  const tpl: UserTemplate = {
    id: `tpl-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`,
    name: input.name.trim() || "Mẫu chưa đặt tên",
    category: input.category?.trim() || "Báo cáo",
    description: input.description?.trim() || "",
    moduleType: input.moduleType ?? "docx",
    htmlContent: input.htmlContent,
    previewSnippet:
      input.previewSnippet?.trim() || extractPreviewSnippet(input.htmlContent ?? ""),
    createdAt: now,
    updatedAt: now,
  };
  const next = [tpl, ...loadUserTemplates()];
  saveUserTemplates(next);
  return tpl;
}

export function renameUserTemplate(
  id: string,
  name: string,
  category?: string,
  description?: string
): UserTemplate[] {
  const now = new Date().toISOString();
  const next = loadUserTemplates().map((t) =>
    t.id === id
      ? {
          ...t,
          name: name.trim() || t.name,
          category: category !== undefined ? category.trim() || t.category : t.category,
          description: description !== undefined ? description.trim() : t.description,
          updatedAt: now,
        }
      : t
  );
  saveUserTemplates(next);
  return next;
}

export function deleteUserTemplate(id: string): UserTemplate[] {
  const next = loadUserTemplates().filter((t) => t.id !== id);
  saveUserTemplates(next);
  return next;
}

export function findUserTemplateById(id?: string): UserTemplate | undefined {
  if (!id) return undefined;
  return loadUserTemplates().find((t) => t.id === id);
}

export function toDocumentTemplate(tpl: UserTemplate): DocumentTemplate {
  return {
    id: tpl.id,
    title: tpl.name,
    description: tpl.description || `Mẫu ${tpl.category.toLowerCase()} do bạn tự lưu.`,
    moduleType: tpl.moduleType,
    category: tpl.category,
    standardBadge: "Mẫu của tôi",
    previewSnippet: tpl.previewSnippet,
    htmlContent: tpl.htmlContent,
    createdAt: tpl.createdAt,
    isBuiltin: false,
  };
}
