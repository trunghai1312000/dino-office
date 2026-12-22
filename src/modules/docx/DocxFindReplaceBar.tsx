import { useEffect, useRef, useState } from "react";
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

export function DocxFindReplaceBar({
  editor,
  open,
  showReplace,
  onToggleReplace,
  onClose,
}: DocxFindReplaceBarProps) {
  const [query, setQuery] = useState("");
  const [replaceText, setReplaceText] = useState("");
  const [caseSensitive, setCaseSensitive] = useState(false);
  const [wholeWord, setWholeWord] = useState(false);
  const [useRegex, setUseRegex] = useState(false);
  const [stats, setStats] = useState<{ total: number; current: number | null }>({
    total: 0,
    current: null,
  });
  const findInputRef = useRef<HTMLInputElement | null>(null);

  useEffect(() => {
    if (open) {
      window.setTimeout(() => findInputRef.current?.focus(), 0);
    } else if (editor && !editor.isDestroyed) {
      editor.commands.clearSearch();
    }
  }, [open, editor]);

  // Sync query & flags to @tiptap/extension-find-and-replace
  useEffect(() => {
    if (!editor || editor.isDestroyed || !open) return;
    editor.commands.setSearchTerm(query);
    editor.commands.setCaseSensitive(caseSensitive);
    editor.commands.setWholeWord(wholeWord);
    editor.commands.setUseRegex(useRegex);
  }, [editor, open, query, caseSensitive, wholeWord, useRegex]);

  useEffect(() => {
    if (!editor || editor.isDestroyed || !open) return;
    editor.commands.setReplaceTerm(replaceText);
  }, [editor, open, replaceText]);

  // Read live match counts from extension storage only while the bar is open
  useEffect(() => {
    if (!editor || editor.isDestroyed || !open) return;
    const syncStats = () => {
      const storage = editor.storage.findAndReplace;
      if (!storage) return;
      const nextTotal = storage.results.length;
      const nextCurrent = storage.currentIndex;
      setStats((prev) =>
        prev.total === nextTotal && prev.current === nextCurrent
          ? prev
          : { total: nextTotal, current: nextCurrent }
      );
    };
    syncStats();
    editor.on("transaction", syncStats);
    return () => {
      editor.off("transaction", syncStats);
    };
  }, [editor, open]);

  if (!open) return null;

  const handleClose = () => {
    if (editor && !editor.isDestroyed) {
      editor.commands.clearSearch();
    }
    setQuery("");
    setStats({ total: 0, current: null });
    onClose();
  };

  const handleNext = () => {
    if (!editor || stats.total === 0) return;
    editor.commands.goToNextResult();
  };

  const handlePrev = () => {
    if (!editor || stats.total === 0) return;
    editor.commands.goToPreviousResult();
  };

  const handleReplaceOne = () => {
    if (!editor || stats.total === 0) return;
    editor.chain().focus().replace().run();
  };

  const handleReplaceAll = () => {
    if (!editor || stats.total === 0) return;
    editor.chain().focus().replaceAll().run();
  };

  const counterLabel = query
    ? stats.total > 0
      ? `${(stats.current ?? 0) + 1} / ${stats.total}`
      : "0 kết quả"
    : "";

  return (
    <div className="no-print shrink-0 bg-slate-50 border-b border-workspace-border px-3 py-2 flex flex-wrap items-center gap-2 text-xs">
      <div className="flex items-center gap-1 bg-white border border-workspace-border rounded-lg px-2 h-8">
        <Search className="w-3.5 h-3.5 text-slate-400 shrink-0" />
        <input
          ref={findInputRef}
          type="text"
          value={query}
          onChange={(e) => setQuery(e.target.value)}
          onKeyDown={(e) => {
            if (e.key === "Enter") {
              e.preventDefault();
              if (e.shiftKey) handlePrev();
              else handleNext();
            } else if (e.key === "Escape") {
              handleClose();
            }
          }}
          placeholder="Tìm từ khóa..."
          className="w-36 sm:w-44 bg-transparent text-xs text-workspace-ink placeholder:text-slate-400 focus:outline-none"
        />

        {/* Match options */}
        <div className="flex items-center gap-0.5 pl-1 border-l border-slate-200">
          <button
            type="button"
            title="Phân biệt chữ hoa / thường (Match case)"
            onClick={() => setCaseSensitive((v) => !v)}
            className={`h-5 px-1.5 rounded text-[10px] font-bold transition-colors ${
              caseSensitive
                ? "bg-blue-100 text-workspace-primary"
                : "text-slate-400 hover:bg-slate-100 hover:text-workspace-ink"
            }`}
          >
            Aa
          </button>
          <button
            type="button"
            disabled={useRegex}
            title="Khớp nguyên từ — hỗ trợ Unicode tiếng Việt (Whole word)"
            onClick={() => setWholeWord((v) => !v)}
            className={`h-5 px-1.5 rounded text-[10px] font-bold transition-colors disabled:opacity-35 ${
              wholeWord && !useRegex
                ? "bg-blue-100 text-workspace-primary"
                : "text-slate-400 hover:bg-slate-100 hover:text-workspace-ink"
            }`}
          >
            W
          </button>
          <button
            type="button"
            title="Biểu thức chính quy RE2 (Regex)"
            onClick={() => setUseRegex((v) => !v)}
            className={`h-5 px-1.5 rounded text-[10px] font-mono font-bold transition-colors ${
              useRegex
                ? "bg-blue-100 text-workspace-primary"
                : "text-slate-400 hover:bg-slate-100 hover:text-workspace-ink"
            }`}
          >
            .*
          </button>
        </div>

        <span className="text-[11px] font-medium text-workspace-muted tabular-nums min-w-[52px] text-right pl-1">
          {counterLabel}
        </span>
      </div>

      <div className="flex items-center gap-0.5">
        <button
          type="button"
          disabled={stats.total === 0}
          onClick={handlePrev}
          title="Kết quả trước (Shift+Enter)"
          className="w-7 h-7 rounded-md flex items-center justify-center text-workspace-muted hover:bg-slate-200/70 disabled:opacity-35"
        >
          <ChevronUp className="w-4 h-4" />
        </button>
        <button
          type="button"
          disabled={stats.total === 0}
          onClick={handleNext}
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
                handleClose();
              }
            }}
            placeholder="Thay bằng..."
            className="w-36 sm:w-40 h-8 px-2.5 rounded-lg bg-white border border-workspace-border text-xs text-workspace-ink placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-workspace-primary/25"
          />
          <Button
            variant="secondary"
            size="sm"
            disabled={stats.total === 0}
            onClick={handleReplaceOne}
          >
            Thay thế
          </Button>
          <Button
            variant="primary"
            size="sm"
            disabled={stats.total === 0}
            onClick={handleReplaceAll}
          >
            Thay tất cả
          </Button>
        </>
      )}

      <button
        type="button"
        onClick={handleClose}
        aria-label="Đóng thanh tìm kiếm"
        className="ml-auto w-7 h-7 rounded-md flex items-center justify-center text-slate-400 hover:text-workspace-ink hover:bg-slate-200/70"
      >
        <X className="w-4 h-4" />
      </button>
    </div>
  );
}
