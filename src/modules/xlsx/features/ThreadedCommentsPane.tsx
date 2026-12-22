import { useState } from "react";
import { CheckCircle2, MessageSquarePlus, RotateCcw, Trash2, X } from "lucide-react";
import { parseReference } from "@/modules/xlsx/ribbon/ribbonUtils";
import { getCtx, selectReference, type SheetsApi } from "@/modules/xlsx/ribbon/sheetCommands";
import {
  addThreadReply,
  createThread,
  deleteThreadItem,
  filterThreads,
  toggleThreadResolved,
  type CellThread,
  type ThreadFilter,
} from "@/modules/xlsx/features/threadedComments";

function formatStamp(iso: string): string {
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso;
  return d.toLocaleString("vi-VN", {
    day: "2-digit",
    month: "2-digit",
    hour: "2-digit",
    minute: "2-digit",
  });
}

export function ThreadedCommentsPane({
  api,
  activeSheetId,
  activeCellRef,
  threads,
  onThreadsChange,
  onClose,
}: {
  api: SheetsApi | null;
  activeSheetId: string;
  activeCellRef: string;
  threads: readonly CellThread[];
  onThreadsChange: (next: CellThread[]) => void;
  onClose: () => void;
}) {
  const [filter, setFilter] = useState<ThreadFilter>("all");
  const [draft, setDraft] = useState("");
  const [replyDrafts, setReplyDrafts] = useState<Record<string, string>>({});

  const visible = filterThreads(threads, activeSheetId, filter);

  const jumpToCell = (cellRef: string) => {
    if (!api) return;
    const ctx = getCtx(api);
    if (!ctx) return;
    const block = parseReference(cellRef, {
      maxRows: ctx.ws.getMaxRows(),
      maxColumns: ctx.ws.getMaxColumns(),
    });
    if (block) selectReference(api, block);
  };

  const addNew = () => {
    if (!draft.trim()) return;
    onThreadsChange([createThread(activeSheetId, activeCellRef, draft), ...threads]);
    setDraft("");
  };

  const submitReply = (threadId: string) => {
    const text = (replyDrafts[threadId] ?? "").trim();
    if (!text) return;
    onThreadsChange(addThreadReply(threads, threadId, text));
    setReplyDrafts((prev) => ({ ...prev, [threadId]: "" }));
  };

  return (
    <aside className="w-80 shrink-0 border-l border-slate-200 bg-white flex flex-col min-h-0">
      <div className="flex items-center justify-between px-3 py-2 border-b border-slate-200 bg-slate-50">
        <h3 className="text-xs font-semibold text-slate-900">Bình luận theo luồng</h3>
        <button type="button" onClick={onClose} className="p-1 rounded hover:bg-slate-200" aria-label="Đóng">
          <X className="w-3.5 h-3.5" />
        </button>
      </div>

      {/* Filter tabs */}
      <div className="flex border-b border-slate-200 px-2 pt-1.5 gap-1 text-[11px]">
        {(
          [
            ["all", "Tất cả"],
            ["open", "Đang mở"],
            ["resolved", "Đã giải quyết"],
          ] as const
        ).map(([id, label]) => (
          <button
            key={id}
            type="button"
            onClick={() => setFilter(id)}
            className={`px-2.5 pb-1.5 font-medium border-b-2 -mb-px ${
              filter === id
                ? "border-emerald-600 text-emerald-700"
                : "border-transparent text-slate-500 hover:text-slate-800"
            }`}
          >
            {label}
          </button>
        ))}
      </div>

      {/* New comment composer */}
      <div className="p-3 border-b border-slate-200 bg-slate-50/70 space-y-2">
        <div className="text-[11px] font-medium text-slate-700 flex items-center gap-1.5">
          <MessageSquarePlus className="w-3.5 h-3.5 text-emerald-700" />
          Bình luận mới tại ô <span className="font-mono font-bold">{activeCellRef}</span>
        </div>
        <textarea
          rows={2}
          className="w-full p-2 rounded-md border border-slate-200 text-xs bg-white resize-none focus:outline-none focus:ring-2 focus:ring-emerald-200"
          placeholder="Nhập nội dung… (Ctrl+Enter để gửi)"
          value={draft}
          onChange={(e) => setDraft(e.target.value)}
          onKeyDown={(e) => {
            if ((e.ctrlKey || e.metaKey) && e.key === "Enter") {
              e.preventDefault();
              addNew();
            }
          }}
        />
        <div className="flex justify-end">
          <button
            type="button"
            disabled={!draft.trim()}
            onClick={addNew}
            className="h-7 px-3 rounded-md bg-emerald-700 text-white text-[11px] font-medium hover:bg-emerald-800 disabled:opacity-40"
          >
            Gửi bình luận
          </button>
        </div>
      </div>

      {/* Thread list */}
      <div className="flex-1 overflow-y-auto p-3 space-y-2.5">
        {visible.length === 0 ? (
          <p className="text-xs text-slate-400 text-center py-6">
            Chưa có bình luận nào ở trang tính này.
          </p>
        ) : (
          visible.map((t) => (
            <div
              key={t.id}
              className={`rounded-lg border p-2.5 space-y-2 text-xs ${
                t.resolved ? "border-slate-200 bg-slate-50 opacity-80" : "border-slate-200 bg-white shadow-sm"
              }`}
            >
              <div className="flex items-center justify-between gap-2">
                <button
                  type="button"
                  onClick={() => jumpToCell(t.cellRef)}
                  className="px-1.5 py-0.5 rounded bg-emerald-50 border border-emerald-200 text-emerald-800 font-mono text-[10.5px] font-semibold hover:bg-emerald-100"
                  title="Nhảy tới ô này"
                >
                  {t.cellRef}
                </button>
                <div className="flex items-center gap-1">
                  <button
                    type="button"
                    title={t.resolved ? "Mở lại bình luận" : "Đánh dấu đã giải quyết"}
                    onClick={() => onThreadsChange(toggleThreadResolved(threads, t.id))}
                    className="p-1 rounded hover:bg-slate-100 text-slate-500 hover:text-emerald-700"
                  >
                    {t.resolved ? <RotateCcw className="w-3.5 h-3.5" /> : <CheckCircle2 className="w-3.5 h-3.5" />}
                  </button>
                  <button
                    type="button"
                    title="Xóa bình luận"
                    onClick={() => onThreadsChange(deleteThreadItem(threads, t.id))}
                    className="p-1 rounded hover:bg-red-50 text-slate-400 hover:text-red-600"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </button>
                </div>
              </div>

              <div>
                <div className="flex items-baseline justify-between gap-2">
                  <span className="font-semibold text-slate-900">{t.author}</span>
                  <span className="text-[10px] text-slate-400">{formatStamp(t.createdAt)}</span>
                </div>
                <p className="text-slate-700 mt-0.5 whitespace-pre-wrap">{t.text}</p>
              </div>

              {t.replies.length > 0 && (
                <div className="pl-2.5 border-l-2 border-slate-200 space-y-1.5">
                  {t.replies.map((r) => (
                    <div key={r.id}>
                      <div className="flex items-baseline justify-between gap-2">
                        <span className="font-medium text-slate-800 text-[11px]">{r.author}</span>
                        <button
                          type="button"
                          onClick={() => onThreadsChange(deleteThreadItem(threads, t.id, r.id))}
                          className="text-slate-400 hover:text-red-600"
                          title="Xóa phản hồi"
                        >
                          <Trash2 className="w-3 h-3" />
                        </button>
                      </div>
                      <p className="text-slate-600 text-[11.5px] whitespace-pre-wrap">{r.text}</p>
                    </div>
                  ))}
                </div>
              )}

              <div className="flex gap-1.5 pt-1">
                <input
                  className="flex-1 h-7 px-2 rounded border border-slate-200 text-[11px] focus:outline-none focus:ring-1 focus:ring-emerald-300"
                  placeholder="Trả lời…"
                  value={replyDrafts[t.id] ?? ""}
                  onChange={(e) => setReplyDrafts((prev) => ({ ...prev, [t.id]: e.target.value }))}
                  onKeyDown={(e) => {
                    if (e.key === "Enter") {
                      e.preventDefault();
                      submitReply(t.id);
                    }
                  }}
                />
                <button
                  type="button"
                  onClick={() => submitReply(t.id)}
                  className="h-7 px-2 rounded bg-slate-100 hover:bg-slate-200 text-[11px] font-medium text-slate-700"
                >
                  Gửi
                </button>
              </div>
            </div>
          ))
        )}
      </div>
    </aside>
  );
}
