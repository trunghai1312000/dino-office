import { useEffect, useState } from "react";
import type { Editor } from "@tiptap/react";
import { ListPlus, ListTree, X } from "lucide-react";

interface OutlineItem {
  pos: number;
  text: string;
  level: 1 | 2 | 3;
}

interface DocxNavigationPaneProps {
  editor: Editor | null;
  open: boolean;
  onClose: () => void;
}

const ADMIN_HEADING_RE =
  /^(?:[A-Z]\.\s|[IVXLC]+\.\s|\d+\.\s|Điều\s+\d+\.|CHƯƠNG\s+[IVXLC\d]+)/;

function extractOutline(editor: Editor): OutlineItem[] {
  const items: OutlineItem[] = [];
  editor.state.doc.forEach((node, pos) => {
    if (node.type.name === "heading") {
      const text = node.textContent.trim();
      if (!text) return;
      const lvl = Math.max(1, Math.min(3, Number(node.attrs.level) || 1)) as 1 | 2 | 3;
      items.push({ pos, text, level: lvl });
    } else if (node.type.name === "paragraph") {
      const text = node.textContent.trim();
      if (!text || text.length > 90) return;
      if (ADMIN_HEADING_RE.test(text)) {
        const level: 1 | 2 | 3 = /^[A-Z]\.\s|^CHƯƠNG/i.test(text)
          ? 1
          : /^[IVXLC]+\.\s/.test(text)
            ? 2
            : 3;
        items.push({ pos, text, level });
      }
    }
  });
  return items;
}

export function DocxNavigationPane({
  editor,
  open,
  onClose,
}: DocxNavigationPaneProps) {
  const [items, setItems] = useState<OutlineItem[]>([]);

  useEffect(() => {
    if (!open || !editor) return;
    let timer: number | null = null;
    const refresh = () => {
      if (timer !== null) window.clearTimeout(timer);
      timer = window.setTimeout(() => {
        setItems(extractOutline(editor));
      }, 180);
    };
    setItems(extractOutline(editor));
    editor.on("update", refresh);
    return () => {
      if (timer !== null) window.clearTimeout(timer);
      editor.off("update", refresh);
    };
  }, [editor, open]);

  if (!open) return null;

  const jumpTo = (pos: number) => {
    if (!editor) return;
    editor
      .chain()
      .focus()
      .setTextSelection(pos + 1)
      .scrollIntoView()
      .run();
  };

  const handleInsertToc = () => {
    if (!editor || items.length === 0) return;
    const escapeHtml = (t: string) =>
      t.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
    const lines = items.map((item) => {
      const indentPt = item.level === 1 ? 0 : item.level === 2 ? 18 : 36;
      const weight = item.level === 1 ? "<strong>" : "";
      const weightEnd = item.level === 1 ? "</strong>" : "";
      return `<p style="margin-left: ${indentPt}pt; margin-bottom: 3pt">${weight}${escapeHtml(item.text)}${weightEnd}</p>`;
    });
    const tocHtml = `<p style="text-align: center; margin-top: 6pt; margin-bottom: 6pt"><strong>MỤC LỤC</strong></p>${lines.join("")}<div data-page-break="true"></div>`;
    editor.chain().focus().insertContent(tocHtml).run();
  };

  return (
    <aside className="no-print w-56 shrink-0 bg-white border-r border-workspace-border flex flex-col min-h-0">
      <div className="h-10 px-3 border-b border-slate-100 flex items-center justify-between">
        <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-workspace-ink">
          <ListTree className="w-3.5 h-3.5 text-workspace-primary" />
          Mục lục
        </span>
        <div className="flex items-center gap-0.5">
          <button
            type="button"
            disabled={items.length === 0}
            onClick={handleInsertToc}
            title="Chèn mục lục tự động vào vị trí con trỏ"
            aria-label="Chèn mục lục"
            className="p-1 rounded text-slate-400 hover:text-workspace-primary hover:bg-blue-50 disabled:opacity-35"
          >
            <ListPlus className="w-3.5 h-3.5" />
          </button>
          <button
            type="button"
            onClick={onClose}
            aria-label="Đóng khung mục lục"
            className="p-1 rounded text-slate-400 hover:text-workspace-ink hover:bg-slate-100"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        </div>
      </div>

      <div className="flex-1 overflow-y-auto p-2 flex flex-col gap-0.5">
        {items.length === 0 ? (
          <p className="px-2 py-4 text-[11px] text-workspace-muted text-center leading-relaxed">
            Chưa có tiêu đề hoặc đề mục (Tiêu đề 1–3, A., I., 1.).
          </p>
        ) : (
          items.map((item) => (
            <button
              key={`${item.pos}-${item.level}`}
              type="button"
              onClick={() => jumpTo(item.pos)}
              title={item.text}
              className={`w-full text-left py-1.5 px-2 rounded-md text-xs truncate transition-colors hover:bg-blue-50 hover:text-workspace-primary ${
                item.level === 1
                  ? "font-semibold text-workspace-ink"
                  : item.level === 2
                    ? "pl-4 font-medium text-slate-700"
                    : "pl-6 text-workspace-muted"
              }`}
            >
              {item.text}
            </button>
          ))
        )}
      </div>
    </aside>
  );
}
