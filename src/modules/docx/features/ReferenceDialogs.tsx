import { useEffect, useMemo, useState } from "react";
import type { Editor } from "@tiptap/react";
import { ArrowRight, Trash2 } from "lucide-react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";
import {
  CAPTION_LABELS,
  NOTE_FORMAT_OPTIONS,
  TOC_STYLES,
  collectBookmarks,
  collectCaptions,
  collectTocHeadings,
  formatCaptionHtml,
  nextCaptionNumber,
  normalizeBookmarkName,
  type CaptionLabel,
  type DocxNoteItem,
  type DocxNoteKind,
  type NoteNumberFormat,
  type TocStyleId,
} from "@/modules/docx/features/referenceEngine";

// ================= Auto TOC Dialog =================

interface AutoTocDialogProps {
  open: boolean;
  editor: Editor | null;
  onClose: () => void;
  onApply: (opts: {
    title: string;
    style: TocStyleId;
    maxLevel: number;
    showPageNumbers: boolean;
  }) => void;
}

export function AutoTocDialog({
  open,
  editor,
  onClose,
  onApply,
}: AutoTocDialogProps) {
  const [title, setTitle] = useState("MỤC LỤC");
  const [style, setStyle] = useState<TocStyleId>("classic");
  const [maxLevel, setMaxLevel] = useState(3);
  const [showPageNumbers, setShowPageNumbers] = useState(true);

  const headings = useMemo(() => {
    if (!open || !editor) return [];
    return collectTocHeadings(editor, maxLevel);
  }, [open, editor, maxLevel]);

  return (
    <Modal
      open={open}
      title="Mục lục tự động (Table of Contents)"
      onClose={onClose}
      footer={
        <>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            disabled={headings.length === 0}
            onClick={() => {
              onApply({ title, style, maxLevel, showPageNumbers });
              onClose();
            }}
          >
            Chèn / Cập nhật mục lục
          </Button>
        </>
      }
    >
      <div className="space-y-3 text-xs">
        <div className="grid grid-cols-2 gap-3">
          <div>
            <label className="block text-[11px] font-medium text-workspace-muted mb-1">
              Tiêu đề mục lục
            </label>
            <input
              type="text"
              value={title}
              onChange={(e) => setTitle(e.target.value)}
              className="w-full h-8 px-2.5 rounded-md border border-workspace-border text-xs"
            />
          </div>
          <div>
            <label className="block text-[11px] font-medium text-workspace-muted mb-1">
              Hiển thị đến cấp
            </label>
            <select
              value={maxLevel}
              onChange={(e) => setMaxLevel(Number(e.target.value))}
              className="w-full h-8 px-2 rounded-md border border-workspace-border text-xs bg-white"
            >
              <option value={1}>Tiêu đề 1</option>
              <option value={2}>Tiêu đề 1 – 2</option>
              <option value={3}>Tiêu đề 1 – 3</option>
              <option value={4}>Tiêu đề 1 – 4</option>
            </select>
          </div>
        </div>

        <div>
          <div className="text-[11px] font-medium text-workspace-muted mb-1">
            Kiểu trình bày
          </div>
          <div className="grid grid-cols-3 gap-2">
            {TOC_STYLES.map((s) => (
              <button
                key={s.id}
                type="button"
                onClick={() => setStyle(s.id)}
                className={`p-2 rounded-lg border text-left transition-colors ${
                  style === s.id
                    ? "border-blue-500 bg-blue-50"
                    : "border-slate-200 bg-white hover:bg-slate-50"
                }`}
              >
                <div className="font-semibold text-workspace-ink">{s.label}</div>
                <div className="text-[10px] text-slate-500">{s.description}</div>
              </button>
            ))}
          </div>
        </div>

        <label className="flex items-center gap-2 text-xs text-slate-700 cursor-pointer">
          <input
            type="checkbox"
            checked={showPageNumbers}
            onChange={(e) => setShowPageNumbers(e.target.checked)}
            className="rounded border-slate-300"
          />
          Hiển thị số trang ước lượng
        </label>

        <div>
          <div className="text-[11px] font-medium text-workspace-muted mb-1">
            Xem trước ({headings.length} đề mục tìm thấy)
          </div>
          <div className="max-h-40 overflow-y-auto rounded-lg border border-slate-200 bg-slate-50 p-2.5 space-y-1">
            {headings.length === 0 ? (
              <div className="text-slate-400 italic text-center py-3">
                Chưa có tiêu đề nào. Hãy áp dụng Tiêu đề 1/2/3 cho các đề mục trước.
              </div>
            ) : (
              headings.map((h, i) => (
                <div
                  key={`${h.pos}-${i}`}
                  style={{ paddingLeft: `${Math.max(0, h.level - 1) * 14}px` }}
                  className="flex items-center justify-between gap-2 text-[11px]"
                >
                  <span className={h.level === 1 ? "font-semibold text-slate-800" : "text-slate-600"}>
                    {h.text}
                  </span>
                  {showPageNumbers && (
                    <span className="text-slate-400 tabular-nums shrink-0">
                      {h.pageApprox}
                    </span>
                  )}
                </div>
              ))
            )}
          </div>
        </div>
      </div>
    </Modal>
  );
}

// ================= Footnote / Endnote Dialog =================

interface FootnoteDialogProps {
  open: boolean;
  footnoteFormat: NoteNumberFormat;
  endnoteFormat: NoteNumberFormat;
  onClose: () => void;
  onInsertNote: (kind: DocxNoteKind, text: string, fmt: NoteNumberFormat) => void;
  onChangeFormats: (fnFmt: NoteNumberFormat, enFmt: NoteNumberFormat) => void;
}

export function FootnoteDialog({
  open,
  footnoteFormat,
  endnoteFormat,
  onClose,
  onInsertNote,
  onChangeFormats,
}: FootnoteDialogProps) {
  const [kind, setKind] = useState<DocxNoteKind>("footnote");
  const [fnFmt, setFnFmt] = useState<NoteNumberFormat>(footnoteFormat);
  const [enFmt, setEnFmt] = useState<NoteNumberFormat>(endnoteFormat);
  const [text, setText] = useState("");

  useEffect(() => {
    if (!open) return;
    setFnFmt(footnoteFormat);
    setEnFmt(endnoteFormat);
    setText("");
  }, [open, footnoteFormat, endnoteFormat]);

  return (
    <Modal
      open={open}
      title="Chú thích chân trang & Cuối tài liệu"
      onClose={onClose}
      footer={
        <>
          <Button
            variant="ghost"
            size="sm"
            className="mr-auto"
            onClick={() => {
              onChangeFormats(fnFmt, enFmt);
              onClose();
            }}
          >
            Chỉ đổi kiểu đánh số
          </Button>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            onClick={() => {
              onChangeFormats(fnFmt, enFmt);
              onInsertNote(
                kind,
                text.trim() || "Nội dung chú thích",
                kind === "footnote" ? fnFmt : enFmt
              );
              onClose();
            }}
          >
            Chèn chú thích
          </Button>
        </>
      }
    >
      <div className="space-y-3 text-xs">
        <div className="grid grid-cols-2 gap-2">
          <button
            type="button"
            onClick={() => setKind("footnote")}
            className={`p-2.5 rounded-lg border text-left ${
              kind === "footnote"
                ? "border-blue-500 bg-blue-50"
                : "border-slate-200 bg-white hover:bg-slate-50"
            }`}
          >
            <div className="font-semibold text-workspace-ink">Chú thích chân trang</div>
            <div className="text-[10px] text-slate-500">Footnote (cuối vùng trang)</div>
          </button>
          <button
            type="button"
            onClick={() => setKind("endnote")}
            className={`p-2.5 rounded-lg border text-left ${
              kind === "endnote"
                ? "border-blue-500 bg-blue-50"
                : "border-slate-200 bg-white hover:bg-slate-50"
            }`}
          >
            <div className="font-semibold text-workspace-ink">Chú thích cuối tài liệu</div>
            <div className="text-[10px] text-slate-500">Endnote (cuối văn bản)</div>
          </button>
        </div>

        <div className="grid grid-cols-2 gap-3">
          <div>
            <label className="block text-[11px] font-medium text-workspace-muted mb-1">
              Kiểu số Footnote
            </label>
            <select
              value={fnFmt}
              onChange={(e) => setFnFmt(e.target.value as NoteNumberFormat)}
              className="w-full h-8 px-2 rounded-md border border-workspace-border text-xs bg-white"
            >
              {NOTE_FORMAT_OPTIONS.map((opt) => (
                <option key={opt.id} value={opt.id}>
                  {opt.label}
                </option>
              ))}
            </select>
          </div>
          <div>
            <label className="block text-[11px] font-medium text-workspace-muted mb-1">
              Kiểu số Endnote
            </label>
            <select
              value={enFmt}
              onChange={(e) => setEnFmt(e.target.value as NoteNumberFormat)}
              className="w-full h-8 px-2 rounded-md border border-workspace-border text-xs bg-white"
            >
              {NOTE_FORMAT_OPTIONS.map((opt) => (
                <option key={opt.id} value={opt.id}>
                  {opt.label}
                </option>
              ))}
            </select>
          </div>
        </div>

        <div>
          <label className="block text-[11px] font-medium text-workspace-muted mb-1">
            Nội dung chú thích
          </label>
          <textarea
            value={text}
            onChange={(e) => setText(e.target.value)}
            rows={3}
            placeholder="Nhập giải thích, nguồn dẫn..."
            className="w-full px-3 py-2 rounded-lg border border-workspace-border text-xs"
          />
        </div>
      </div>
    </Modal>
  );
}

// ================= Bookmark Dialog =================

interface BookmarkDialogProps {
  open: boolean;
  editor: Editor | null;
  onClose: () => void;
  onNotify: (msg: string) => void;
}

export function BookmarkDialog({
  open,
  editor,
  onClose,
  onNotify,
}: BookmarkDialogProps) {
  const [name, setName] = useState("");
  const [rev, setRev] = useState(0);

  const bookmarks = useMemo(() => {
    if (!open || !editor) return [];
    void rev;
    return collectBookmarks(editor);
  }, [open, editor, rev]);

  const normalized = normalizeBookmarkName(name);

  const handleAdd = () => {
    if (!editor || !normalized) return;
    const { from, to } = editor.state.selection;
    if (from === to) {
      editor
        .chain()
        .focus()
        .insertContent(`<span data-docx-bookmark="${normalized}">${normalized}</span>`)
        .run();
    } else {
      editor.chain().focus().setDocxBookmark(normalized).run();
    }
    setName("");
    setRev((r) => r + 1);
    onNotify(`Đã thêm dấu trang "${normalized}"`);
  };

  const handleJump = (pos: number) => {
    if (!editor) return;
    editor.chain().focus().setTextSelection(pos).scrollIntoView().run();
    onClose();
  };

  const handleRemove = (bmName: string) => {
    if (!editor) return;
    const { tr, doc } = editor.state;
    const markType = editor.schema.marks.docxBookmark;
    if (!markType) return;
    doc.descendants((node, pos) => {
      if (!node.isText) return;
      const hit = node.marks.find(
        (m) => m.type === markType && m.attrs.name === bmName
      );
      if (hit) {
        tr.removeMark(pos, pos + node.nodeSize, hit);
      }
    });
    editor.view.dispatch(tr);
    setRev((r) => r + 1);
    onNotify(`Đã xóa dấu trang "${bmName}"`);
  };

  return (
    <Modal
      open={open}
      title="Quản lý Dấu trang (Bookmark)"
      onClose={onClose}
      footer={
        <Button variant="primary" size="sm" onClick={onClose}>
          Đóng
        </Button>
      }
    >
      <div className="space-y-3 text-xs">
        <div className="flex items-end gap-2">
          <div className="flex-1">
            <label className="block text-[11px] font-medium text-workspace-muted mb-1">
              Tên dấu trang (tự thay dấu cách bằng &quot;_&quot;)
            </label>
            <input
              type="text"
              value={name}
              onChange={(e) => setName(e.target.value)}
              placeholder="Ví dụ: Muc_1_Gioi_thieu"
              className="w-full h-8 px-2.5 rounded-md border border-workspace-border text-xs"
              onKeyDown={(e) => {
                if (e.key === "Enter") handleAdd();
              }}
            />
          </div>
          <Button
            variant="primary"
            size="sm"
            disabled={!normalized}
            onClick={handleAdd}
          >
            Thêm
          </Button>
        </div>

        <div className="border border-slate-200 rounded-lg divide-y divide-slate-100 max-h-52 overflow-y-auto">
          {bookmarks.length === 0 ? (
            <div className="py-6 text-center text-slate-400 italic">
              Tài liệu chưa có dấu trang nào.
            </div>
          ) : (
            bookmarks.map((bm) => (
              <div
                key={bm.name}
                className="px-3 py-2 flex items-center justify-between gap-2 hover:bg-slate-50"
              >
                <div className="min-w-0">
                  <div className="font-semibold text-workspace-ink truncate">
                    {bm.name}
                  </div>
                  <div className="text-[10px] text-slate-500 truncate">
                    {bm.text || "(Vị trí rỗng)"}
                  </div>
                </div>
                <div className="flex items-center gap-1 shrink-0">
                  <button
                    type="button"
                    onClick={() => handleJump(bm.pos)}
                    className="px-2 py-1 rounded border border-slate-200 hover:bg-blue-50 text-[11px] text-blue-700 inline-flex items-center gap-1"
                  >
                    <ArrowRight className="w-3 h-3" /> Đi tới
                  </button>
                  <button
                    type="button"
                    title="Xóa dấu trang"
                    onClick={() => handleRemove(bm.name)}
                    className="p-1 rounded text-slate-400 hover:text-status-danger hover:bg-red-50"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                  </button>
                </div>
              </div>
            ))
          )}
        </div>
      </div>
    </Modal>
  );
}

// ================= Cross-Reference Dialog =================

type CrossRefKind = "heading" | "bookmark" | "caption" | "note";
type CrossRefDisplay = "full" | "label" | "text";

interface CrossReferenceDialogProps {
  open: boolean;
  editor: Editor | null;
  notes: DocxNoteItem[];
  onClose: () => void;
  onInsert: (text: string) => void;
}

export function CrossReferenceDialog({
  open,
  editor,
  notes,
  onClose,
  onInsert,
}: CrossReferenceDialogProps) {
  const [kind, setKind] = useState<CrossRefKind>("heading");
  const [display, setDisplay] = useState<CrossRefDisplay>("full");
  const [selectedIdx, setSelectedIdx] = useState(0);

  const targets = useMemo(() => {
    if (!open || !editor) return [];
    if (kind === "heading") {
      return collectTocHeadings(editor, 4).map((h) => ({
        label: `Mục: ${h.text}`,
        full: h.text,
        short: h.text.split(" ")[0] || h.text,
        text: h.text,
      }));
    }
    if (kind === "bookmark") {
      return collectBookmarks(editor).map((b) => ({
        label: b.name,
        full: b.text || b.name,
        short: b.name,
        text: b.text || b.name,
      }));
    }
    if (kind === "caption") {
      return collectCaptions(editor).map((c) => {
        const m = /^([^:.—]+)([:.—]?\s*(.*))$/.exec(c.text);
        return {
          label: c.text,
          full: c.text,
          short: m?.[1]?.trim() || c.label,
          text: m?.[3]?.trim() || c.text,
        };
      });
    }
    return notes.map((n, i) => ({
      label: `[${i + 1}] ${n.text.slice(0, 48)}`,
      full: `[${i + 1}] ${n.text}`,
      short: `[${i + 1}]`,
      text: n.text,
    }));
  }, [open, editor, kind, notes]);

  useEffect(() => {
    setSelectedIdx(0);
  }, [kind, open]);

  const chosen = targets[selectedIdx];

  return (
    <Modal
      open={open}
      title="Chèn tham chiếu chéo (Cross-Reference)"
      onClose={onClose}
      footer={
        <>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            disabled={!chosen}
            onClick={() => {
              if (!chosen) return;
              const value =
                display === "label"
                  ? chosen.short
                  : display === "text"
                    ? chosen.text
                    : chosen.full;
              onInsert(value);
              onClose();
            }}
          >
            Chèn tham chiếu
          </Button>
        </>
      }
    >
      <div className="space-y-3 text-xs">
        <div className="grid grid-cols-2 gap-3">
          <div>
            <label className="block text-[11px] font-medium text-workspace-muted mb-1">
              Loại đối tượng tham chiếu
            </label>
            <select
              value={kind}
              onChange={(e) => setKind(e.target.value as CrossRefKind)}
              className="w-full h-8 px-2 rounded-md border border-workspace-border text-xs bg-white"
            >
              <option value="heading">Tiêu đề (Heading)</option>
              <option value="bookmark">Dấu trang (Bookmark)</option>
              <option value="caption">Chú thích đối tượng (Caption)</option>
              <option value="note">Chú thích chân (Footnote/Endnote)</option>
            </select>
          </div>
          <div>
            <label className="block text-[11px] font-medium text-workspace-muted mb-1">
              Chèn nội dung hiển thị
            </label>
            <select
              value={display}
              onChange={(e) => setDisplay(e.target.value as CrossRefDisplay)}
              className="w-full h-8 px-2 rounded-md border border-workspace-border text-xs bg-white"
            >
              <option value="full">Toàn bộ nội dung</option>
              <option value="label">Chỉ nhãn &amp; số</option>
              <option value="text">Chỉ phần văn bản</option>
            </select>
          </div>
        </div>

        <div className="border border-slate-200 rounded-lg max-h-48 overflow-y-auto divide-y divide-slate-100">
          {targets.length === 0 ? (
            <div className="py-6 text-center text-slate-400 italic">
              Không tìm thấy đối tượng nào thuộc loại này.
            </div>
          ) : (
            targets.map((item, idx) => (
              <button
                key={idx}
                type="button"
                onClick={() => setSelectedIdx(idx)}
                className={`w-full px-3 py-2 text-left text-xs transition-colors ${
                  idx === selectedIdx
                    ? "bg-blue-50 text-blue-800 font-medium"
                    : "hover:bg-slate-50 text-slate-700"
                }`}
              >
                {item.label}
              </button>
            ))
          )}
        </div>
      </div>
    </Modal>
  );
}

// ================= Caption Dialog =================

interface CaptionDialogProps {
  open: boolean;
  editor: Editor | null;
  onClose: () => void;
  onInsert: (html: string) => void;
}

export function CaptionDialog({
  open,
  editor,
  onClose,
  onInsert,
}: CaptionDialogProps) {
  const [label, setLabel] = useState<CaptionLabel>("Hình");
  const [separator, setSeparator] = useState<":" | "." | "—">(":");
  const [title, setTitle] = useState("");

  const nextNum = useMemo(() => {
    if (!open || !editor) return 1;
    return nextCaptionNumber(editor, label);
  }, [open, editor, label]);

  useEffect(() => {
    if (open) setTitle("");
  }, [open]);

  return (
    <Modal
      open={open}
      title="Chèn chú thích đối tượng (Caption)"
      onClose={onClose}
      footer={
        <>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            onClick={() => {
              onInsert(formatCaptionHtml(label, nextNum, title, separator));
              onClose();
            }}
          >
            Chèn chú thích
          </Button>
        </>
      }
    >
      <div className="space-y-3 text-xs">
        <div className="grid grid-cols-2 gap-3">
          <div>
            <label className="block text-[11px] font-medium text-workspace-muted mb-1">
              Nhãn đối tượng
            </label>
            <select
              value={label}
              onChange={(e) => setLabel(e.target.value as CaptionLabel)}
              className="w-full h-8 px-2 rounded-md border border-workspace-border text-xs bg-white"
            >
              {CAPTION_LABELS.map((l) => (
                <option key={l} value={l}>
                  {l}
                </option>
              ))}
            </select>
          </div>
          <div>
            <label className="block text-[11px] font-medium text-workspace-muted mb-1">
              Dấu phân cách
            </label>
            <select
              value={separator}
              onChange={(e) => setSeparator(e.target.value as ":" | "." | "—")}
              className="w-full h-8 px-2 rounded-md border border-workspace-border text-xs bg-white"
            >
              <option value=":">Dấu hai chấm (:)</option>
              <option value=".">Dấu chấm (.)</option>
              <option value="—">Gạch ngang (—)</option>
            </select>
          </div>
        </div>

        <div>
          <label className="block text-[11px] font-medium text-workspace-muted mb-1">
            Mô tả chú thích
          </label>
          <input
            type="text"
            value={title}
            onChange={(e) => setTitle(e.target.value)}
            placeholder="Ví dụ: Sơ đồ kiến trúc hệ thống"
            className="w-full h-8 px-2.5 rounded-md border border-workspace-border text-xs"
          />
        </div>

        <div className="rounded-lg border border-slate-200 bg-slate-50 px-3 py-2 text-center italic text-slate-700">
          <strong>
            {label} {nextNum}
          </strong>
          {title.trim() ? `${separator} ${title.trim()}` : ""}
        </div>
      </div>
    </Modal>
  );
}
