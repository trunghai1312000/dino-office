import { Trash2 } from "lucide-react";
import {
  formatNoteMarker,
  type DocxNoteItem,
  type NoteNumberFormat,
} from "@/modules/docx/features/referenceEngine";

interface PageNoteAreasProps {
  notes: DocxNoteItem[];
  footnoteFormat: NoteNumberFormat;
  endnoteFormat: NoteNumberFormat;
  onUpdateText: (id: string, text: string) => void;
  onDelete: (id: string) => void;
  onJumpToRef: (id: string) => void;
}

export function PageNoteAreas({
  notes,
  footnoteFormat,
  endnoteFormat,
  onUpdateText,
  onDelete,
  onJumpToRef,
}: PageNoteAreasProps) {
  const footnotes = notes.filter((n) => n.kind === "footnote");
  const endnotes = notes.filter((n) => n.kind === "endnote");

  if (footnotes.length === 0 && endnotes.length === 0) return null;

  const renderGroup = (
    title: string,
    items: DocxNoteItem[],
    fmt: NoteNumberFormat
  ) => (
    <div className="vn-docx-notes-area">
      <div className="vn-docx-notes-rule" />
      <div className="no-print text-[10px] font-semibold uppercase tracking-wide text-slate-400 mb-1">
        {title}
      </div>
      <div className="space-y-1.5">
        {items.map((note, idx) => {
          const marker = formatNoteMarker(idx + 1, fmt);
          return (
            <div key={note.id} className="flex items-start gap-2 group">
              <button
                type="button"
                title="Nhảy tới vị trí trong văn bản"
                onClick={() => onJumpToRef(note.id)}
                className="text-[11px] font-bold text-blue-700 hover:underline leading-5 shrink-0 min-w-[18px] text-left"
              >
                {marker}.
              </button>
              <input
                type="text"
                value={note.text}
                onChange={(e) => onUpdateText(note.id, e.target.value)}
                className="flex-1 bg-transparent border-b border-transparent hover:border-slate-200 focus:border-blue-400 focus:outline-none text-[10.5pt] leading-5 text-slate-800 px-0.5"
              />
              <button
                type="button"
                title="Xóa chú thích"
                onClick={() => onDelete(note.id)}
                className="no-print opacity-0 group-hover:opacity-100 p-1 rounded text-slate-400 hover:text-status-danger hover:bg-red-50 transition-opacity shrink-0"
              >
                <Trash2 className="w-3 h-3" />
              </button>
            </div>
          );
        })}
      </div>
    </div>
  );

  return (
    <div>
      {footnotes.length > 0 &&
        renderGroup("Chú thích chân trang (Footnotes)", footnotes, footnoteFormat)}
      {endnotes.length > 0 &&
        renderGroup("Chú thích cuối tài liệu (Endnotes)", endnotes, endnoteFormat)}
    </div>
  );
}
