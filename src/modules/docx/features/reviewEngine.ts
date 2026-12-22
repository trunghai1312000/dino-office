import type { Editor } from "@tiptap/core";
import type { CommentInfo } from "@/engines/docx-engine";

/**
 * Helpers for Track Changes (Accept / Reject) and Comment threads.
 * 100% offline, pure TypeScript.
 */

export type MarkupViewMode = "all" | "none" | "original";

export interface TrackedChangeItem {
  from: number;
  to: number;
  kind: "ins" | "del";
  text: string;
  author: string;
  date: string;
}

export function collectTrackedChanges(editor: Editor): TrackedChangeItem[] {
  const items: TrackedChangeItem[] = [];
  const insType = editor.schema.marks.trackInsertion;
  const delType = editor.schema.marks.trackDeletion;
  if (!insType && !delType) return items;

  editor.state.doc.descendants((node, pos) => {
    if (!node.isText) return;
    const insMark = insType ? node.marks.find((m) => m.type === insType) : undefined;
    const delMark = delType ? node.marks.find((m) => m.type === delType) : undefined;
    const active = delMark
      ? { kind: "del" as const, mark: delMark }
      : insMark
        ? { kind: "ins" as const, mark: insMark }
        : null;
    if (!active) return;

    const author = String(active.mark.attrs.author ?? "Người dùng");
    const date = String(active.mark.attrs.date ?? "");
    const text = node.text ?? "";
    const from = pos;
    const to = pos + node.nodeSize;

    const prev = items[items.length - 1];
    if (
      prev &&
      prev.to === from &&
      prev.kind === active.kind &&
      prev.author === author &&
      prev.date === date
    ) {
      prev.to = to;
      prev.text += text;
    } else {
      items.push({ from, to, kind: active.kind, text, author, date });
    }
  });

  return items;
}

export function acceptTrackedChangeRange(
  editor: Editor,
  item: TrackedChangeItem
): void {
  const { tr, schema } = editor.state;
  if (item.kind === "ins") {
    if (schema.marks.trackInsertion) {
      tr.removeMark(item.from, item.to, schema.marks.trackInsertion);
    }
  } else {
    tr.delete(item.from, item.to);
  }
  editor.view.dispatch(tr);
}

export function rejectTrackedChangeRange(
  editor: Editor,
  item: TrackedChangeItem
): void {
  const { tr, schema } = editor.state;
  if (item.kind === "ins") {
    tr.delete(item.from, item.to);
  } else if (schema.marks.trackDeletion) {
    tr.removeMark(item.from, item.to, schema.marks.trackDeletion);
  }
  editor.view.dispatch(tr);
}

export function findTrackedChangeAtCursor(
  editor: Editor
): TrackedChangeItem | null {
  const items = collectTrackedChanges(editor);
  if (items.length === 0) return null;
  const { from, to } = editor.state.selection;
  const hit = items.find((c) => c.from <= to && c.to >= from);
  return hit ?? items[0] ?? null;
}

export function acceptAllTrackedChanges(editor: Editor): number {
  const items = collectTrackedChanges(editor);
  if (items.length === 0) return 0;
  const { tr, schema } = editor.state;
  for (let i = items.length - 1; i >= 0; i--) {
    const item = items[i]!;
    if (item.kind === "ins") {
      if (schema.marks.trackInsertion) {
        tr.removeMark(item.from, item.to, schema.marks.trackInsertion);
      }
    } else {
      tr.delete(item.from, item.to);
    }
  }
  editor.view.dispatch(tr);
  return items.length;
}

export function rejectAllTrackedChanges(editor: Editor): number {
  const items = collectTrackedChanges(editor);
  if (items.length === 0) return 0;
  const { tr, schema } = editor.state;
  for (let i = items.length - 1; i >= 0; i--) {
    const item = items[i]!;
    if (item.kind === "ins") {
      tr.delete(item.from, item.to);
    } else if (schema.marks.trackDeletion) {
      tr.removeMark(item.from, item.to, schema.marks.trackDeletion);
    }
  }
  editor.view.dispatch(tr);
  return items.length;
}

export function makeNextCommentId(comments: readonly CommentInfo[]): string {
  let max = 0;
  for (const c of comments) {
    const n = parseInt(c.id, 10);
    if (Number.isFinite(n) && n > max) max = n;
  }
  return String(max + 1);
}

export function makeInitials(author: string): string {
  const parts = author.trim().split(/\s+/).filter(Boolean);
  if (parts.length === 0) return "VN";
  return parts
    .slice(-2)
    .map((p) => p[0]?.toUpperCase() || "")
    .join("");
}
