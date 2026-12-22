import { useState } from "react";
import { BookOpen, Pencil, Plus, Quote, Trash2, X } from "lucide-react";
import { Button } from "@/components/ui/Button";
import {
  CITATION_STYLES,
  type CitationStyleId,
  type SourceInfo,
} from "@/modules/docx/features/referenceEngine";

interface CitationsPaneProps {
  open: boolean;
  sources: SourceInfo[];
  style: CitationStyleId;
  onClose: () => void;
  onChangeStyle: (style: CitationStyleId) => void;
  onAddSource: (source: SourceInfo) => void;
  onUpdateSource: (source: SourceInfo) => void;
  onDeleteSource: (tag: string) => void;
  onInsertCitation: (source: SourceInfo) => void;
  onInsertBibliography: () => void;
}

const SOURCE_TYPES = [
  { value: "Book", label: "Sách" },
  { value: "JournalArticle", label: "Bài báo khoa học" },
  { value: "Report", label: "Báo cáo" },
  { value: "InternetSite", label: "Trang web" },
  { value: "Misc", label: "Khác" },
];

const EMPTY_FORM: SourceInfo = {
  tag: "",
  type: "Book",
  author: "",
  title: "",
  year: String(new Date().getFullYear()),
  publisher: "",
  city: "",
  url: "",
};

function makeSourceTag(author: string, year: string, existing: SourceInfo[]): string {
  const baseWord =
    author
      .split(/[;,]/)[0]
      ?.trim()
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/[^a-zA-Z0-9]/g, "") || "Src";
  const base = `${baseWord.slice(0, 10)}${year.replace(/\D/g, "").slice(0, 4) || "ND"}`;
  let tag = base;
  let i = 2;
  while (existing.some((s) => s.tag === tag)) {
    tag = `${base}_${i++}`;
  }
  return tag;
}

export function CitationsPane({
  open,
  sources,
  style,
  onClose,
  onChangeStyle,
  onAddSource,
  onUpdateSource,
  onDeleteSource,
  onInsertCitation,
  onInsertBibliography,
}: CitationsPaneProps) {
  const [formOpen, setFormOpen] = useState(false);
  const [editingTag, setEditingTag] = useState<string | null>(null);
  const [form, setForm] = useState<SourceInfo>(EMPTY_FORM);

  if (!open) return null;

  const startNew = () => {
    setEditingTag(null);
    setForm(EMPTY_FORM);
    setFormOpen(true);
  };

  const startEdit = (src: SourceInfo) => {
    setEditingTag(src.tag);
    setForm({ ...src });
    setFormOpen(true);
  };

  const handleSave = () => {
    if (!form.title.trim()) return;
    if (editingTag) {
      onUpdateSource({ ...form, tag: editingTag });
    } else {
      const tag = form.tag.trim() || makeSourceTag(form.author, form.year, sources);
      onAddSource({ ...form, tag });
    }
    setFormOpen(false);
    setEditingTag(null);
    setForm(EMPTY_FORM);
  };

  return (
    <aside className="no-print w-80 shrink-0 bg-white border-l border-workspace-border flex flex-col min-h-0">
      <div className="h-10 shrink-0 px-3 border-b border-workspace-border flex items-center justify-between gap-2">
        <div className="flex items-center gap-1.5 text-xs font-semibold text-workspace-ink">
          <BookOpen className="w-3.5 h-3.5 text-workspace-primary" />
          <span>Nguồn &amp; Trích dẫn ({sources.length})</span>
        </div>
        <button
          type="button"
          onClick={onClose}
          title="Đóng bảng trích dẫn"
          className="w-6 h-6 rounded flex items-center justify-center text-workspace-muted hover:bg-slate-100"
        >
          <X className="w-3.5 h-3.5" />
        </button>
      </div>

      <div className="p-3 border-b border-slate-100 space-y-2 bg-slate-50/40">
        <div className="flex items-center justify-between gap-2">
          <label className="text-[11px] font-medium text-workspace-muted shrink-0">
            Kiểu trích dẫn:
          </label>
          <select
            value={style}
            onChange={(e) => onChangeStyle(e.target.value as CitationStyleId)}
            className="h-7 flex-1 px-2 rounded border border-workspace-border text-xs bg-white"
          >
            {CITATION_STYLES.map((st) => (
              <option key={st.id} value={st.id}>
                {st.name}
              </option>
            ))}
          </select>
        </div>
        <Button
          variant="secondary"
          size="sm"
          className="w-full"
          icon={<Plus className="w-3.5 h-3.5" />}
          onClick={startNew}
        >
          Thêm nguồn tham khảo mới
        </Button>
      </div>

      <div className="flex-1 overflow-y-auto p-3 space-y-2.5 bg-slate-50/50">
        {formOpen && (
          <div className="rounded-lg border border-blue-200 bg-white p-2.5 space-y-2 shadow-sm text-xs">
            <div className="font-semibold text-blue-800">
              {editingTag ? `Sửa nguồn (${editingTag})` : "Nguồn tham khảo mới"}
            </div>
            <select
              value={form.type}
              onChange={(e) => setForm({ ...form, type: e.target.value })}
              className="w-full h-7 px-2 rounded border border-workspace-border text-xs bg-white"
            >
              {SOURCE_TYPES.map((st) => (
                <option key={st.value} value={st.value}>
                  {st.label}
                </option>
              ))}
            </select>
            <input
              type="text"
              value={form.title}
              onChange={(e) => setForm({ ...form, title: e.target.value })}
              placeholder="Tiêu đề tài liệu *"
              className="w-full h-7 px-2 rounded border border-workspace-border text-xs"
            />
            <input
              type="text"
              value={form.author}
              onChange={(e) => setForm({ ...form, author: e.target.value })}
              placeholder="Tác giả (Họ, Tên; Họ, Tên)"
              className="w-full h-7 px-2 rounded border border-workspace-border text-xs"
            />
            <div className="grid grid-cols-2 gap-1.5">
              <input
                type="text"
                value={form.year}
                onChange={(e) => setForm({ ...form, year: e.target.value })}
                placeholder="Năm"
                className="h-7 px-2 rounded border border-workspace-border text-xs"
              />
              <input
                type="text"
                value={form.city ?? ""}
                onChange={(e) => setForm({ ...form, city: e.target.value })}
                placeholder="Nơi xuất bản"
                className="h-7 px-2 rounded border border-workspace-border text-xs"
              />
            </div>
            <input
              type="text"
              value={form.publisher ?? ""}
              onChange={(e) => setForm({ ...form, publisher: e.target.value })}
              placeholder="Nhà xuất bản / Tạp chí"
              className="w-full h-7 px-2 rounded border border-workspace-border text-xs"
            />
            <input
              type="url"
              value={form.url ?? ""}
              onChange={(e) => setForm({ ...form, url: e.target.value })}
              placeholder="Đường dẫn URL (nếu có)"
              className="w-full h-7 px-2 rounded border border-workspace-border text-xs"
            />
            <div className="flex justify-end gap-1.5 pt-1">
              <Button
                variant="ghost"
                size="sm"
                onClick={() => {
                  setFormOpen(false);
                  setEditingTag(null);
                }}
              >
                Hủy
              </Button>
              <Button
                variant="primary"
                size="sm"
                disabled={!form.title.trim()}
                onClick={handleSave}
              >
                Lưu nguồn
              </Button>
            </div>
          </div>
        )}

        {sources.length === 0 ? (
          <div className="text-center py-8 px-3 text-xs text-workspace-muted">
            Chưa có nguồn tham khảo nào. Bấm nút phía trên để thêm nguồn trích dẫn.
          </div>
        ) : (
          sources.map((src) => (
            <div
              key={src.tag}
              className="rounded-lg border border-workspace-border bg-white p-2.5 shadow-sm space-y-1.5"
            >
              <div className="flex items-start justify-between gap-2">
                <div className="min-w-0">
                  <div className="text-xs font-semibold text-workspace-ink leading-snug break-words">
                    {src.title}
                  </div>
                  <div className="text-[11px] text-slate-600 truncate">
                    {src.author || "Không rõ tác giả"} {src.year ? `(${src.year})` : ""}
                  </div>
                </div>
                <span className="text-[9.5px] font-mono text-slate-400 shrink-0">
                  {src.tag}
                </span>
              </div>
              <div className="flex items-center justify-between gap-1 pt-1 border-t border-slate-100">
                <button
                  type="button"
                  onClick={() => onInsertCitation(src)}
                  className="px-2 py-1 rounded bg-blue-50 hover:bg-blue-100 text-blue-700 text-[11px] font-medium inline-flex items-center gap-1"
                >
                  <Quote className="w-3 h-3" /> Chèn trích dẫn
                </button>
                <div className="flex items-center gap-0.5">
                  <button
                    type="button"
                    title="Sửa nguồn"
                    onClick={() => startEdit(src)}
                    className="p-1 rounded text-slate-500 hover:bg-slate-100"
                  >
                    <Pencil className="w-3 h-3" />
                  </button>
                  <button
                    type="button"
                    title="Xóa nguồn"
                    onClick={() => onDeleteSource(src.tag)}
                    className="p-1 rounded text-slate-400 hover:text-status-danger hover:bg-red-50"
                  >
                    <Trash2 className="w-3 h-3" />
                  </button>
                </div>
              </div>
            </div>
          ))
        )}
      </div>

      <div className="p-3 border-t border-workspace-border bg-white">
        <Button
          variant="primary"
          size="sm"
          className="w-full"
          disabled={sources.length === 0}
          onClick={onInsertBibliography}
        >
          Chèn / Cập nhật Danh mục TLTK
        </Button>
      </div>
    </aside>
  );
}
