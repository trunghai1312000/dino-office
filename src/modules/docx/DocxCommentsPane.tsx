import { useState } from "react";
import {
  CheckCircle2,
  MessageSquarePlus,
  MessageSquareText,
  Reply,
  RotateCcw,
  Trash2,
  X,
} from "lucide-react";
import type { CommentInfo } from "@/engines/docx-engine";
import { Button } from "@/components/ui/Button";
import { makeInitials } from "@/modules/docx/features/reviewEngine";

interface DocxCommentsPaneProps {
  open: boolean;
  comments: CommentInfo[];
  authorName: string;
  onChangeAuthorName: (name: string) => void;
  onAddComment: (text: string) => void;
  onReplyComment: (parentId: string, text: string) => void;
  onToggleResolve: (id: string) => void;
  onDeleteComment: (id: string) => void;
  onClose: () => void;
}

function formatCommentDate(iso?: string): string {
  if (!iso) return "";
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso;
  return d.toLocaleString("vi-VN", {
    day: "2-digit",
    month: "2-digit",
    year: "numeric",
    hour: "2-digit",
    minute: "2-digit",
  });
}

export function DocxCommentsPane({
  open,
  comments,
  authorName,
  onChangeAuthorName,
  onAddComment,
  onReplyComment,
  onToggleResolve,
  onDeleteComment,
  onClose,
}: DocxCommentsPaneProps) {
  const [newText, setNewText] = useState("");
  const [replyingTo, setReplyingTo] = useState<string | null>(null);
  const [replyText, setReplyText] = useState("");

  if (!open) return null;

  const roots = comments.filter((c) => !c.parentId);
  const repliesByParent = new Map<string, CommentInfo[]>();
  for (const c of comments) {
    if (!c.parentId) continue;
    const list = repliesByParent.get(c.parentId) ?? [];
    list.push(c);
    repliesByParent.set(c.parentId, list);
  }

  const handleAdd = () => {
    const trimmed = newText.trim();
    if (!trimmed) return;
    onAddComment(trimmed);
    setNewText("");
  };

  const handleReply = (parentId: string) => {
    const trimmed = replyText.trim();
    if (!trimmed) return;
    onReplyComment(parentId, trimmed);
    setReplyText("");
    setReplyingTo(null);
  };

  const renderCard = (comment: CommentInfo, isReply: boolean) => {
    const initials = comment.initials || makeInitials(comment.author || "?");
    return (
      <div
        key={comment.id}
        className={`rounded-lg border p-2.5 bg-white shadow-sm ${
          isReply ? "ml-4 mt-1.5 border-blue-100 bg-blue-50/20" : "border-workspace-border"
        } ${comment.done ? "opacity-70" : ""}`}
      >
        <div className="flex items-start justify-between gap-2 mb-1">
          <div className="flex items-center gap-2 min-w-0">
            <span className="w-6 h-6 rounded-full bg-blue-50 text-blue-700 border border-blue-200 text-[10px] font-bold flex items-center justify-center shrink-0">
              {initials}
            </span>
            <div className="min-w-0">
              <div className="text-[11px] font-semibold text-workspace-ink truncate">
                {comment.author || "Không rõ tác giả"}
              </div>
              {comment.date && (
                <div className="text-[10px] text-workspace-muted truncate">
                  {formatCommentDate(comment.date)}
                </div>
              )}
            </div>
          </div>
          {comment.done && (
            <span
              title="Đã giải quyết"
              className="inline-flex items-center gap-0.5 text-[10px] text-green-700 bg-green-50 border border-green-200 px-1.5 py-0.5 rounded shrink-0"
            >
              <CheckCircle2 className="w-2.5 h-2.5" />
              Xong
            </span>
          )}
        </div>

        <p className="text-xs text-slate-700 whitespace-pre-wrap leading-relaxed break-words">
          {comment.text || "(Không có nội dung)"}
        </p>

        <div className="flex items-center justify-between gap-1 mt-2 pt-1.5 border-t border-slate-100 text-[10.5px]">
          <div className="flex items-center gap-1">
            {!isReply && (
              <button
                type="button"
                onClick={() => {
                  setReplyingTo(replyingTo === comment.id ? null : comment.id);
                  setReplyText("");
                }}
                className="px-1.5 py-0.5 rounded hover:bg-blue-50 text-blue-700 inline-flex items-center gap-0.5"
              >
                <Reply className="w-3 h-3" /> Trả lời
              </button>
            )}
            <button
              type="button"
              onClick={() => onToggleResolve(comment.id)}
              className="px-1.5 py-0.5 rounded hover:bg-slate-100 text-slate-600 inline-flex items-center gap-0.5"
            >
              {comment.done ? (
                <>
                  <RotateCcw className="w-3 h-3" /> Mở lại
                </>
              ) : (
                <>
                  <CheckCircle2 className="w-3 h-3" /> Xong
                </>
              )}
            </button>
          </div>
          <button
            type="button"
            title="Xóa bình luận"
            onClick={() => onDeleteComment(comment.id)}
            className="p-1 rounded text-slate-400 hover:text-status-danger hover:bg-red-50"
          >
            <Trash2 className="w-3 h-3" />
          </button>
        </div>

        {!isReply && replyingTo === comment.id && (
          <div className="mt-2 space-y-1.5">
            <textarea
              value={replyText}
              onChange={(e) => setReplyText(e.target.value)}
              rows={2}
              placeholder="Nhập câu trả lời..."
              className="w-full px-2 py-1.5 rounded border border-blue-200 text-xs bg-white focus:outline-none focus:ring-1 focus:ring-blue-400"
            />
            <div className="flex justify-end gap-1">
              <Button variant="ghost" size="sm" onClick={() => setReplyingTo(null)}>
                Hủy
              </Button>
              <Button
                variant="primary"
                size="sm"
                disabled={!replyText.trim()}
                onClick={() => handleReply(comment.id)}
              >
                Gửi
              </Button>
            </div>
          </div>
        )}
      </div>
    );
  };

  return (
    <aside className="no-print w-80 shrink-0 bg-white border-l border-workspace-border flex flex-col min-h-0">
      <div className="h-10 shrink-0 px-3 border-b border-workspace-border flex items-center justify-between gap-2">
        <div className="flex items-center gap-1.5 text-xs font-semibold text-workspace-ink">
          <MessageSquareText className="w-3.5 h-3.5 text-workspace-primary" />
          <span>Bình luận ({comments.length})</span>
        </div>
        <button
          type="button"
          onClick={onClose}
          title="Đóng khung bình luận"
          className="w-6 h-6 rounded flex items-center justify-center text-workspace-muted hover:bg-slate-100 hover:text-workspace-ink"
        >
          <X className="w-3.5 h-3.5" />
        </button>
      </div>

      {/* Add new comment */}
      <div className="p-2.5 border-b border-slate-200 bg-slate-50/40 space-y-2">
        <input
          type="text"
          value={authorName}
          onChange={(e) => onChangeAuthorName(e.target.value)}
          placeholder="Tên người nhận xét"
          className="w-full h-7 px-2 rounded border border-workspace-border text-[11px] bg-white"
        />
        <textarea
          value={newText}
          onChange={(e) => setNewText(e.target.value)}
          rows={2}
          placeholder="Nhập bình luận mới cho đoạn/chữ đang chọn..."
          className="w-full px-2 py-1.5 rounded border border-workspace-border text-xs bg-white focus:outline-none focus:ring-1 focus:ring-blue-400"
        />
        <Button
          variant="primary"
          size="sm"
          className="w-full"
          disabled={!newText.trim()}
          icon={<MessageSquarePlus className="w-3.5 h-3.5" />}
          onClick={handleAdd}
        >
          Thêm bình luận
        </Button>
      </div>

      <div className="flex-1 overflow-y-auto p-3 space-y-2.5 bg-slate-50/50">
        {comments.length === 0 ? (
          <div className="text-center py-8 px-3 text-xs text-workspace-muted">
            Chưa có bình luận nào. Bôi đen văn bản rồi thêm nhận xét ở trên.
          </div>
        ) : (
          roots.map((root) => (
            <div key={root.id}>
              {renderCard(root, false)}
              {(repliesByParent.get(root.id) ?? []).map((rep) => renderCard(rep, true))}
            </div>
          ))
        )}
      </div>
    </aside>
  );
}
