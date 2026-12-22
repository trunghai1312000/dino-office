import type { LocalAiAction } from "@/services/localAiService";
import type { ModuleType } from "@/types";

/**
 * Lightweight live bridge allowing the lazy-loaded LocalAiDrawer to read
 * context from and execute user-confirmed actions on whichever module
 * (DOCX / XLSX / PDF) is currently active — with ZERO heavy imports.
 */

export interface AiModuleContext {
  moduleType: ModuleType;
  title: string;
  summary: string;
  selection?: string;
}

export interface AiModuleBridge {
  moduleType: ModuleType;
  getContext: () => Promise<AiModuleContext> | AiModuleContext;
  executeAction: (
    action: LocalAiAction
  ) => Promise<{ ok: boolean; message: string }>;
}

let activeBridge: AiModuleBridge | null = null;
const listeners = new Set<() => void>();

export function registerAiModuleBridge(bridge: AiModuleBridge): void {
  activeBridge = bridge;
  for (const fn of listeners) fn();
}

export function unregisterAiModuleBridge(moduleType: ModuleType): void {
  if (activeBridge?.moduleType === moduleType) {
    activeBridge = null;
    for (const fn of listeners) fn();
  }
}

export function getActiveAiBridge(): AiModuleBridge | null {
  return activeBridge;
}

export function subscribeAiBridge(listener: () => void): () => void {
  listeners.add(listener);
  return () => listeners.delete(listener);
}

function escapeHtml(raw: string): string {
  return raw
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function renderInlineMarkdown(raw: string): string {
  let s = escapeHtml(raw);
  s = s.replace(/\*\*(.+?)\*\*/g, "<strong>$1</strong>");
  s = s.replace(/(?<!\*)\*([^*]+?)\*(?!\*)/g, "<em>$1</em>");
  s = s.replace(/`([^`]+?)`/g, "<code>$1</code>");
  return s;
}

/**
 * Safely converts AI-generated Markdown into clean semantic HTML for insertion
 * into Tiptap (`docx_insert` / `docx_replace_selection`). Escapes all raw HTML.
 */
export function markdownToSafeDocxHtml(md: string): string {
  const lines = md.replace(/\r\n/g, "\n").split("\n");
  const out: string[] = [];
  let inList = false;
  let tableRows: string[][] = [];

  const flushList = () => {
    if (inList) {
      out.push("</ul>");
      inList = false;
    }
  };

  const flushTable = () => {
    if (tableRows.length === 0) return;
    const rows = tableRows.filter(
      (r) => !r.every((cell) => /^:?-{2,}:?$/.test(cell.trim()))
    );
    if (rows.length > 0) {
      out.push("<table><tbody>");
      rows.forEach((row, rIdx) => {
        const tag = rIdx === 0 ? "th" : "td";
        out.push(
          `<tr>${row.map((c) => `<${tag}>${renderInlineMarkdown(c.trim())}</${tag}>`).join("")}</tr>`
        );
      });
      out.push("</tbody></table>");
    }
    tableRows = [];
  };

  for (const rawLine of lines) {
    const trimmed = rawLine.trim();
    if (!trimmed) {
      flushList();
      flushTable();
      continue;
    }

    // Markdown pipe table row
    if (trimmed.startsWith("|") && trimmed.endsWith("|")) {
      flushList();
      const cells = trimmed
        .slice(1, -1)
        .split("|")
        .map((c) => c.trim());
      tableRows.push(cells);
      continue;
    }
    flushTable();

    const hMatch = trimmed.match(/^(#{1,3})\s+(.+)$/);
    if (hMatch) {
      flushList();
      const level = hMatch[1]!.length;
      out.push(`<h${level}>${renderInlineMarkdown(hMatch[2]!)}</h${level}>`);
      continue;
    }

    const liMatch = trimmed.match(/^[-*•]\s+(.+)$/);
    if (liMatch) {
      if (!inList) {
        out.push("<ul>");
        inList = true;
      }
      out.push(`<li>${renderInlineMarkdown(liMatch[1]!)}</li>`);
      continue;
    }

    flushList();
    out.push(`<p>${renderInlineMarkdown(trimmed)}</p>`);
  }

  flushList();
  flushTable();
  return out.join("");
}
