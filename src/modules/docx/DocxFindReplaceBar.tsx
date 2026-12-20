import { useEffect, useMemo, useRef, useState } from "react";
import type { Editor } from "@tiptap/react";
import { ChevronDown, ChevronUp, Replace, Search, X } from "lucide-react";
import { Button } from "@/components/ui/Button";

interface DocxFindReplaceBarProps {
  editor: Editor | null;
  open: boolean;
  showReplace: boolean;
  onToggleReplace: () => void;
  onClose: () => void;
}

interface TextMatch {
  from: number;
  to: number;
}

function findMatchesInEditor(editor: Editor | null, query: string): TextMatch[] {
  if (!editor) return [];
  const trimmed = query;
  if (!trimmed) return [];
  const lowerQuery = trimmed.toLowerCase();
  const matches: TextMatch[] = [];

  editor.state.doc.descendants((node, pos) => {
    if (!node.isText || !node.text) return;
    const lowerText = node.text.toLowerCase();
    let idx = 0;
    while (idx < lowerText.length) {
      const found = lowerText.indexOf(lowerQuery, idx);
      if (found === -1) break;
      matches.push({
        from: pos + found,
        to: pos + found + trimmed.length,
      });
      idx = found + trimmed.length;
    }
  });

  return matches;
}

export function DocxFindReplaceBar({
  editor,
  open,
  showReplace,
  onToggleReplace,
  onClose,
}: DocxFindReplaceBarProps) {
  const [query, setQuery] = useState("");
  const [replaceText, setReplaceText] = useState("");
  const [activeIdx, setActiveIdx] = useState(0);
  const [version, setVersion] = useState(0);
  const findInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    if (open) {
      window.setTimeout(() => findInputRef.current?.focus(), 0);
    }
  }, [open]);

  useEffect(() => {
    if (!editor || !open) return;
    const bump = () => setVersion((v) => v + 1);
    editor.on("update", bump);
    return () => {
      editor.off("update", bump);
    };
  }, [editor, open]);

  const matches = useMemo(
    () => findMatchesInEditor(editor, query),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [editor, query, version]
  );

  useEffect(() => {
    if (matches.length === 0) {
      setActiveIdx(0);
    } else if (activeIdx >= matches.length) {
      setActiveIdx(0);
    }
  }, [matches.length, activeIdx]);

  if (!open) return null;

  const selectMatch = (index: number) => {
    if (!editor || matches.length === 0) return;
    const normalized = (index + matches.length) % matches.length;
    const match = matches[normalized];
    setActiveIdx(normalized);
    editor
      .chain()
      .focus()
      .setTextSelection({ from: match.from, to: match.to })
      .scrollIntoView()
      .run();
  };

  const handleReplaceOne = () => {
    if (!editor || matches.length === 0) return;
    const safeIdx = Math.min(activeIdx, matches.length - 1);
    const match = matches[safeIdx];
    editor
      .chain()
      .focus()
      .insertContentAt({ from: match.from, to: match.to }, replaceText)
      .run();
  };

  const handleReplaceAll = () => {
    if (!editor || matches.length === 0) return;
    // Apply replacements in reverse document order in a single atomic transaction
    // so earlier positions are never invalidated.
    const tr = editor.state.tr;
    for (let i = matches.length - 1; i >= 0; i--) {
      const m = matches[i];
      tr.insertText(replaceText, m.from, m.to);
    }
    editor.view.dispatch(tr);
    editor.commands.focus();
  };

  return (
    <div className="no-print shrink-0 bg-slate-50 border-b border-workspace-border px-3 py-2 flex flex-wrap items-center gap-2 text-xs">
      <div className="flex items-center gap-1.5 bg-white border border-workspace-border rounded-lg px-2 h-8">
        <Search className="w-3.5 h-3.5 text-slate-400 shrink-0" />
        <input
          ref={findInputRef}
          type="text"
          value={query}
          onChange={(e) => {
            setQuery(e.target.value);
            setActiveIdx(0);
          }}
          onKeyDown={(e) => {
            if (e.key === "Enter") {
              e.preventDefault();
              selectMatch(e.shiftKey ? activeIdx - 1 : activeIdx + 1);
            } else if (e.key === "Escape") {
              onClose();
            }
          }}
          placeholder="Tìm từ khóa..."
          className="w-40 sm:w-48 bg-transparent text-xs text-workspace-ink placeholder:text-slate-400 focus:outline-none"
        />
        <span className="text-[11px] font-medium text-workspace-muted tabular-nums min-w-[44px] text-right">
          {query
            ? matches.length > 0
              ? `${activeIdx + 1} / ${matches.length}`
              : "0 kết quả"
            : ""}
        </span>
      </div>

      <div className="flex items-center gap-0.5">
        <button
          type="button"
          disabled={matches.length === 0}
          onClick={() => selectMatch(activeIdx - 1)}
          title="Kết quả trước (Shift+Enter)"
          className="w-7 h-7 rounded-md flex items-center justify-center text-workspace-muted hover:bg-slate-200/70 disabled:opacity-35"
        >
          <ChevronUp className="w-4 h-4" />
        </button>
        <button
          type="button"
          disabled={matches.length === 0}
          onClick={() => selectMatch(activeIdx + 1)}
          title="Kết quả tiếp (Enter)"
          className="w-7 h-7 rounded-md flex items-center justify-center text-workspace-muted hover:bg-slate-200/70 disabled:opacity-35"
        >
          <ChevronDown className="w-4 h-4" />
        </button>
      </div>

      <button
        type="button"
        onClick={onToggleReplace}
        className={`h-7 px-2 rounded-md text-[11px] font-medium flex items-center gap-1 transition-colors ${
          showReplace
            ? "bg-blue-50 text-workspace-primary"
            : "text-workspace-muted hover:bg-slate-200/70"
        }`}
      >
        <Replace className="w-3.5 h-3.5" />
        Thay thế
      </button>

      {showReplace && (
        <>
          <input
            type="text"
            value={replaceText}
            onChange={(e) => setReplaceText(e.target.value)}
            onKeyDown={(e) => {
              if (e.key === "Enter") {
                e.preventDefault();
                handleReplaceOne();
              } else if (e.key === "Escape") {
                onClose();
              }
            }}
            placeholder="Thay bằng..."
            className="w-40 h-8 px-2.5 rounded-lg bg-white border border-workspace-border text-xs text-workspace-ink placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-workspace-primary/25"
          />
          <Button
            variant="secondary"
            size="sm"
            disabled={matches.length === 0}
            onClick={handleReplaceOne}
          >
            Thay thế
          </Button>
          <Button
            variant="primary"
            size="sm"
            disabled={matches.length === 0}
            onClick={handleReplaceAll}
          >
            Thay tất cả
          </Button>
        </>
      )}

      <button
        type="button"
        onClick={onClose}
        aria-label="Đóng thanh tìm kiếm"
        className="ml-auto w-7 h-7 rounded-md flex items-center justify-center text-slate-400 hover:text-workspace-ink hover:bg-slate-200/70"
      >
        <X className="w-4 h-4" />
      </button>
    </div>
  );
}
