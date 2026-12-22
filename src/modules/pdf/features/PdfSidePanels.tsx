import { useRef } from "react";
import {
  CheckCircle2,
  FileDiff,
  FormInput,
  MessageSquareText,
  Paperclip,
  RotateCcw,
  Trash2,
  Upload,
  X,
} from "lucide-react";
import { Button } from "@/components/ui/Button";
import type {
  ExistingAcroField,
  PdfFormFieldDraft,
  PdfStickyNote,
} from "@/modules/pdf/features/pdfAnnotationsEngine";
import type { PdfPageDiffResult } from "@/modules/pdf/features/pdfProEngine";

// ================= Notes / Comments Panel =================

export function PdfCommentsPanel({
  open,
  notes,
  selectedNoteId,
  onJumpPage,
  onUpdateNote,
  onDeleteNote,
  onClose,
}: {
  open: boolean;
  notes: PdfStickyNote[];
  selectedNoteId: string | null;
  onJumpPage: (page: number) => void;
  onUpdateNote: (id: string, partial: Partial<PdfStickyNote>) => void;
  onDeleteNote: (id: string) => void;
  onClose: () => void;
}) {
  if (!open) return null;
  return (
    <aside className="no-print w-80 shrink-0 bg-white border-l border-workspace-border flex flex-col min-h-0">
      <div className="h-10 shrink-0 px-3 border-b border-workspace-border flex items-center justify-between">
        <div className="flex items-center gap-1.5 text-xs font-semibold text-workspace-ink">
          <MessageSquareText className="w-4 h-4 text-amber-500" />
          <span>Ghi chú ({notes.length})</span>
        </div>
        <button
          type="button"
          onClick={onClose}
          className="w-6 h-6 rounded flex items-center justify-center text-workspace-muted hover:bg-slate-100"
        >
          <X className="w-3.5 h-3.5" />
        </button>
      </div>
      <div className="flex-1 overflow-y-auto p-3 space-y-2.5 bg-slate-50/50 text-xs">
        {notes.length === 0 ? (
          <div className="text-center py-8 text-workspace-muted">
            Chọn công cụ &quot;Ghi chú&quot; trên Ribbon rồi bấm lên trang PDF để thả ghim.
          </div>
        ) : (
          notes.map((n, i) => (
            <div
              key={n.id}
              className={`rounded-lg border p-2.5 bg-white space-y-1.5 ${
                selectedNoteId === n.id ? "border-amber-400 ring-1 ring-amber-200" : "border-slate-200"
              }`}
            >
              <div className="flex items-center justify-between">
                <button
                  type="button"
                  onClick={() => onJumpPage(n.page)}
                  className="text-[11px] font-semibold text-blue-700 hover:underline"
                >
                  #{i + 1} · Trang {n.page}
                </button>
                <div className="flex items-center gap-1">
                  <button
                    type="button"
                    title={n.resolved ? "Mở lại" : "Đánh dấu đã xong"}
                    onClick={() => onUpdateNote(n.id, { resolved: !n.resolved })}
                    className="p-1 rounded hover:bg-slate-100 text-slate-500"
                  >
                    {n.resolved ? (
                      <RotateCcw className="w-3 h-3 text-emerald-600" />
                    ) : (
                      <CheckCircle2 className="w-3 h-3" />
                    )}
                  </button>
                  <button
                    type="button"
                    title="Xóa ghi chú"
                    onClick={() => onDeleteNote(n.id)}
                    className="p-1 rounded hover:bg-red-50 text-slate-400 hover:text-status-danger"
                  >
                    <Trash2 className="w-3 h-3" />
                  </button>
                </div>
              </div>
              <textarea
                value={n.text}
                onChange={(e) => onUpdateNote(n.id, { text: e.target.value })}
                rows={2}
                className="w-full px-2 py-1 rounded border border-slate-200 text-xs focus:outline-none focus:ring-1 focus:ring-amber-400"
              />
            </div>
          ))
        )}
      </div>
    </aside>
  );
}

// ================= Form Panel =================

export function PdfFormPanel({
  open,
  existingFields,
  draftFields,
  updates,
  onChangeUpdate,
  onUpdateDraft,
  onDeleteDraft,
  onSaveForms,
  onClose,
}: {
  open: boolean;
  existingFields: ExistingAcroField[];
  draftFields: PdfFormFieldDraft[];
  updates: Record<string, { value?: string; checked?: boolean }>;
  onChangeUpdate: (name: string, patch: { value?: string; checked?: boolean }) => void;
  onUpdateDraft: (id: string, patch: Partial<PdfFormFieldDraft>) => void;
  onDeleteDraft: (id: string) => void;
  onSaveForms: () => Promise<void>;
  onClose: () => void;
}) {
  if (!open) return null;
  return (
    <aside className="no-print w-80 shrink-0 bg-white border-l border-workspace-border flex flex-col min-h-0">
      <div className="h-10 shrink-0 px-3 border-b border-workspace-border flex items-center justify-between">
        <div className="flex items-center gap-1.5 text-xs font-semibold text-workspace-ink">
          <FormInput className="w-4 h-4 text-blue-600" />
          <span>Biểu mẫu ({existingFields.length + draftFields.length})</span>
        </div>
        <button
          type="button"
          onClick={onClose}
          className="w-6 h-6 rounded flex items-center justify-center text-workspace-muted hover:bg-slate-100"
        >
          <X className="w-3.5 h-3.5" />
        </button>
      </div>
      <div className="flex-1 overflow-y-auto p-3 space-y-2.5 bg-slate-50/50 text-xs">
        {existingFields.length === 0 && draftFields.length === 0 ? (
          <div className="text-center py-8 text-workspace-muted">
            PDF chưa có trường biểu mẫu. Dùng công cụ &quot;Ô nhập&quot; hoặc &quot;Hộp kiểm&quot; ở tab Biểu mẫu để thêm mới.
          </div>
        ) : (
          <>
            {existingFields.map((f) => {
              const cur = updates[f.name];
              return (
                <div key={f.name} className="rounded border border-slate-200 bg-white p-2 space-y-1">
                  <div className="font-medium text-workspace-ink">{f.name}</div>
                  {f.kind === "checkbox" ? (
                    <label className="flex items-center gap-2 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={cur?.checked ?? f.checked}
                        onChange={(e) => onChangeUpdate(f.name, { checked: e.target.checked })}
                      />
                      Đã chọn
                    </label>
                  ) : (
                    <input
                      type="text"
                      value={cur?.value ?? f.value}
                      onChange={(e) => onChangeUpdate(f.name, { value: e.target.value })}
                      className="w-full h-7 px-2 rounded border border-slate-200 text-xs"
                    />
                  )}
                </div>
              );
            })}
            {draftFields.map((d) => (
              <div key={d.id} className="rounded border border-blue-200 bg-blue-50/30 p-2 space-y-1.5">
                <div className="flex items-center justify-between gap-2">
                  <input
                    type="text"
                    value={d.name}
                    onChange={(e) => onUpdateDraft(d.id, { name: e.target.value })}
                    className="flex-1 h-6 px-1.5 rounded border border-blue-200 bg-white text-[11px] font-medium"
                  />
                  <button
                    type="button"
                    onClick={() => onDeleteDraft(d.id)}
                    className="p-1 rounded text-slate-400 hover:text-status-danger"
                  >
                    <Trash2 className="w-3 h-3" />
                  </button>
                </div>
                {d.kind === "checkbox" ? (
                  <label className="flex items-center gap-2 cursor-pointer text-[11px]">
                    <input
                      type="checkbox"
                      checked={d.checked}
                      onChange={(e) => onUpdateDraft(d.id, { checked: e.target.checked })}
                    />
                    Mặc định đánh dấu (Trang {d.page})
                  </label>
                ) : (
                  <input
                    type="text"
                    value={d.value}
                    onChange={(e) => onUpdateDraft(d.id, { value: e.target.value })}
                    placeholder={`Giá trị (Trang ${d.page})`}
                    className="w-full h-7 px-2 rounded border border-slate-200 bg-white text-xs"
                  />
                )}
              </div>
            ))}
          </>
        )}
      </div>
      <div className="p-3 border-t border-workspace-border bg-white">
        <Button
          variant="primary"
          size="sm"
          className="w-full"
          disabled={existingFields.length === 0 && draftFields.length === 0}
          onClick={() => void onSaveForms()}
        >
          Lưu biểu mẫu vào PDF
        </Button>
      </div>
    </aside>
  );
}

// ================= Compare PDF Panel =================

export function PdfComparePanel({
  open,
  results,
  comparing,
  onPickCompareFile,
  onJumpPage,
  onClose,
}: {
  open: boolean;
  results: PdfPageDiffResult[];
  comparing: boolean;
  onPickCompareFile: (file: File) => Promise<void>;
  onJumpPage: (page: number) => void;
  onClose: () => void;
}) {
  const inputRef = useRef<HTMLInputElement>(null);
  if (!open) return null;
  const changedCount = results.filter((r) => r.hasChanges).length;
  return (
    <aside className="no-print w-80 shrink-0 bg-white border-l border-workspace-border flex flex-col min-h-0">
      <div className="h-10 shrink-0 px-3 border-b border-workspace-border flex items-center justify-between">
        <div className="flex items-center gap-1.5 text-xs font-semibold text-workspace-ink">
          <FileDiff className="w-4 h-4 text-indigo-600" />
          <span>So sánh PDF</span>
        </div>
        <button
          type="button"
          onClick={onClose}
          className="w-6 h-6 rounded flex items-center justify-center text-workspace-muted hover:bg-slate-100"
        >
          <X className="w-3.5 h-3.5" />
        </button>
      </div>
      <div className="p-3 border-b border-slate-100">
        <input
          ref={inputRef}
          type="file"
          accept=".pdf"
          className="hidden"
          onChange={(e) => {
            const f = e.target.files?.[0];
            if (f) void onPickCompareFile(f);
            e.target.value = "";
          }}
        />
        <Button
          variant="primary"
          size="sm"
          className="w-full"
          disabled={comparing}
          icon={<Upload className="w-3.5 h-3.5" />}
          onClick={() => inputRef.current?.click()}
        >
          {comparing ? "Đang đối chiếu..." : "Chọn tệp PDF thứ 2 để so sánh"}
        </Button>
      </div>
      <div className="flex-1 overflow-y-auto p-3 space-y-2.5 bg-slate-50/50 text-xs">
        {results.length > 0 && (
          <div className="text-[11px] text-slate-600">
            Phát hiện khác biệt ở <strong>{changedCount}</strong> / {results.length} trang.
          </div>
        )}
        {results.map((r) => (
          <div
            key={r.pageNumber}
            className="rounded-lg border border-slate-200 bg-white p-2.5 space-y-1.5"
          >
            <button
              type="button"
              onClick={() => onJumpPage(r.pageNumber)}
              className="text-xs font-semibold text-blue-700 hover:underline"
            >
              Trang {r.pageNumber} {r.hasChanges ? "• Có thay đổi" : "• Giống nhau"}
            </button>
            {r.hasChanges && (
              <div className="max-h-32 overflow-y-auto text-[11px] leading-relaxed whitespace-pre-wrap">
                {r.chunks.map((ch, idx) => {
                  if (ch.kind === "keep") {
                    const rg = ch.left ?? ch.right;
                    const src = ch.left ? r.leftText : r.rightText;
                    return <span key={idx}>{rg ? src.slice(rg[0], rg[1]) : ""}</span>;
                  }
                  if (ch.kind === "del") {
                    return (
                      <del key={idx} className="bg-red-100 text-red-700 line-through">
                        {ch.left ? r.leftText.slice(ch.left[0], ch.left[1]) : ""}
                      </del>
                    );
                  }
                  return (
                    <ins key={idx} className="bg-blue-100 text-blue-700 underline">
                      {ch.right ? r.rightText.slice(ch.right[0], ch.right[1]) : ""}
                    </ins>
                  );
                })}
              </div>
            )}
          </div>
        ))}
      </div>
    </aside>
  );
}

// ================= Attachments Panel =================

export function PdfAttachmentsPanel({
  open,
  attachments,
  onAttachFile,
  onClose,
}: {
  open: boolean;
  attachments: Array<{ name: string; size: number }>;
  onAttachFile: (file: File) => Promise<void>;
  onClose: () => void;
}) {
  const inputRef = useRef<HTMLInputElement>(null);
  if (!open) return null;
  return (
    <aside className="no-print w-72 shrink-0 bg-white border-l border-workspace-border flex flex-col min-h-0">
      <div className="h-10 shrink-0 px-3 border-b border-workspace-border flex items-center justify-between">
        <div className="flex items-center gap-1.5 text-xs font-semibold text-workspace-ink">
          <Paperclip className="w-4 h-4 text-slate-600" />
          <span>Tệp đính kèm ({attachments.length})</span>
        </div>
        <button
          type="button"
          onClick={onClose}
          className="w-6 h-6 rounded flex items-center justify-center text-workspace-muted hover:bg-slate-100"
        >
          <X className="w-3.5 h-3.5" />
        </button>
      </div>
      <div className="p-3 border-b border-slate-100">
        <input
          ref={inputRef}
          type="file"
          className="hidden"
          onChange={(e) => {
            const f = e.target.files?.[0];
            if (f) void onAttachFile(f);
            e.target.value = "";
          }}
        />
        <Button
          variant="primary"
          size="sm"
          className="w-full"
          icon={<Upload className="w-3.5 h-3.5" />}
          onClick={() => inputRef.current?.click()}
        >
          Nhúng tệp vào PDF
        </Button>
      </div>
      <div className="flex-1 overflow-y-auto p-3 space-y-2 bg-slate-50/50 text-xs">
        {attachments.length === 0 ? (
          <div className="text-center py-8 text-workspace-muted">
            Chưa có tệp nào được nhúng trong phiên này.
          </div>
        ) : (
          attachments.map((att, i) => (
            <div
              key={`${att.name}-${i}`}
              className="rounded border border-slate-200 bg-white p-2 flex items-center justify-between gap-2"
            >
              <span className="truncate font-medium text-workspace-ink">{att.name}</span>
              <span className="text-[10px] text-slate-400 tabular-nums shrink-0">
                {(att.size / 1024).toFixed(1)} KB
              </span>
            </div>
          ))
        )}
      </div>
    </aside>
  );
}
