import { useRef, useState } from "react";
import { FileDiff, Loader2, Upload } from "lucide-react";
import {
  compareDocuments,
  diffText,
  parseDocx,
  type CompareGranularity,
  type CompareSummary,
  type TextChunk,
} from "@/engines/docx-engine";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";
import { getParsedDocForTab } from "@/modules/docx/docxEngineBridge";

interface CompareDocumentsDialogProps {
  open: boolean;
  tabId: string;
  currentText: string;
  defaultAuthor: string;
  onClose: () => void;
  onApplyRedlineBytes: (bytes: Uint8Array) => Promise<void>;
}

export function CompareDocumentsDialog({
  open,
  tabId,
  currentText,
  defaultAuthor,
  onClose,
  onApplyRedlineBytes,
}: CompareDocumentsDialogProps) {
  const [origName, setOrigName] = useState("Tài liệu đang mở");
  const [origBytes, setOrigBytes] = useState<Uint8Array | null>(null);
  const [revName, setRevName] = useState("");
  const [revBytes, setRevBytes] = useState<Uint8Array | null>(null);
  const [author, setAuthor] = useState(defaultAuthor);
  const [granularity, setGranularity] = useState<CompareGranularity>("word");
  const [ignoreCase, setIgnoreCase] = useState(false);
  const [ignoreWhitespace, setIgnoreWhitespace] = useState(false);
  const [ignoreFormatting, setIgnoreFormatting] = useState(false);

  const [running, setRunning] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [summary, setSummary] = useState<CompareSummary | null>(null);
  const [redlineBytes, setRedlineBytes] = useState<Uint8Array | null>(null);
  const [textDiffPreview, setTextDiffPreview] = useState<{
    left: string;
    right: string;
    chunks: TextChunk[];
  } | null>(null);

  const origInputRef = useRef<HTMLInputElement>(null);
  const revInputRef = useRef<HTMLInputElement>(null);

  const handlePickFile = async (
    file: File | undefined,
    which: "orig" | "rev"
  ) => {
    if (!file) return;
    const buf = new Uint8Array(await file.arrayBuffer());
    setError(null);
    setSummary(null);
    setRedlineBytes(null);
    setTextDiffPreview(null);
    if (which === "orig") {
      setOrigName(file.name);
      setOrigBytes(buf);
    } else {
      setRevName(file.name);
      setRevBytes(buf);
    }
  };

  const handleRunCompare = async () => {
    if (!revBytes) {
      setError("Vui lòng chọn tệp .docx bản sửa đổi để so sánh.");
      return;
    }
    setRunning(true);
    setError(null);
    setSummary(null);
    setRedlineBytes(null);
    setTextDiffPreview(null);

    try {
      const revParsed = await parseDocx(revBytes);
      const origParsed = origBytes
        ? await parseDocx(origBytes)
        : getParsedDocForTab(tabId);

      if (origParsed) {
        const ignore: Array<"case" | "whitespace" | "formatting"> = [];
        if (ignoreCase) ignore.push("case");
        if (ignoreWhitespace) ignore.push("whitespace");
        if (ignoreFormatting) ignore.push("formatting");
        const result = await compareDocuments(origParsed, revParsed, {
          author: author.trim() || "VN-Office",
          granularity,
          ignore,
        });
        setSummary(result.summary);
        setRedlineBytes(result.bytes);
      } else {
        // Fallback quick plain-text diff when active doc is an unsaved draft
        const revPlain = revParsed.blocks
          .map((b) => (b.runs ?? []).map((r) => r.text ?? "").join(""))
          .join("\n");
        const chunks = diffText(currentText, revPlain, granularity, {
          case: ignoreCase,
          whitespace: ignoreWhitespace,
        });
        setTextDiffPreview({ left: currentText, right: revPlain, chunks });
      }
    } catch (err) {
      setError(
        err instanceof Error
          ? `Không thể so sánh tài liệu: ${err.message}`
          : "Không thể so sánh tài liệu."
      );
    } finally {
      setRunning(false);
    }
  };

  const handleApply = async () => {
    if (!redlineBytes) return;
    setRunning(true);
    try {
      await onApplyRedlineBytes(redlineBytes);
      onClose();
    } catch (err) {
      setError(
        err instanceof Error ? err.message : "Không thể nạp bản đối chiếu."
      );
    } finally {
      setRunning(false);
    }
  };

  return (
    <Modal
      open={open}
      title="So sánh hai tài liệu (.docx)"
      onClose={onClose}
      footer={
        <>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Đóng
          </Button>
          {redlineBytes ? (
            <Button
              variant="primary"
              size="sm"
              disabled={running}
              onClick={() => void handleApply()}
            >
              Áp dụng bản đối chiếu (Redline)
            </Button>
          ) : (
            <Button
              variant="primary"
              size="sm"
              disabled={running || !revBytes}
              icon={
                running ? (
                  <Loader2 className="w-3.5 h-3.5 animate-spin" />
                ) : (
                  <FileDiff className="w-3.5 h-3.5" />
                )
              }
              onClick={() => void handleRunCompare()}
            >
              Chạy so sánh
            </Button>
          )}
        </>
      }
    >
      <div className="space-y-3 text-xs">
        <div className="grid grid-cols-2 gap-3">
          <div className="rounded-lg border border-slate-200 p-2.5 space-y-1.5">
            <div className="font-semibold text-workspace-ink">Tài liệu gốc</div>
            <div className="text-[11px] text-slate-600 truncate" title={origName}>
              {origName}
            </div>
            <input
              ref={origInputRef}
              type="file"
              accept=".docx"
              className="hidden"
              onChange={(e) => void handlePickFile(e.target.files?.[0], "orig")}
            />
            <Button
              variant="secondary"
              size="sm"
              icon={<Upload className="w-3 h-3" />}
              onClick={() => origInputRef.current?.click()}
            >
              Chọn tệp khác...
            </Button>
          </div>

          <div className="rounded-lg border border-slate-200 p-2.5 space-y-1.5">
            <div className="font-semibold text-workspace-ink">Bản sửa đổi (.docx)</div>
            <div className="text-[11px] text-slate-600 truncate" title={revName}>
              {revName || "Chưa chọn tệp"}
            </div>
            <input
              ref={revInputRef}
              type="file"
              accept=".docx"
              className="hidden"
              onChange={(e) => void handlePickFile(e.target.files?.[0], "rev")}
            />
            <Button
              variant="secondary"
              size="sm"
              icon={<Upload className="w-3 h-3" />}
              onClick={() => revInputRef.current?.click()}
            >
              Chọn bản sửa đổi...
            </Button>
          </div>
        </div>

        <div className="grid grid-cols-2 gap-3">
          <div>
            <label className="block text-[11px] font-medium text-workspace-muted mb-1">
              Nhãn tác giả đối chiếu
            </label>
            <input
              type="text"
              value={author}
              onChange={(e) => setAuthor(e.target.value)}
              className="w-full h-8 px-2.5 rounded-md border border-workspace-border text-xs"
            />
          </div>
          <div>
            <label className="block text-[11px] font-medium text-workspace-muted mb-1">
              Mức chi tiết so sánh
            </label>
            <select
              value={granularity}
              onChange={(e) => setGranularity(e.target.value as CompareGranularity)}
              className="w-full h-8 px-2 rounded-md border border-workspace-border text-xs bg-white"
            >
              <option value="word">Theo từng từ</option>
              <option value="char">Theo từng ký tự</option>
            </select>
          </div>
        </div>

        <div className="flex flex-wrap gap-4 text-[11px] text-slate-700">
          <label className="flex items-center gap-1.5 cursor-pointer">
            <input
              type="checkbox"
              checked={ignoreCase}
              onChange={(e) => setIgnoreCase(e.target.checked)}
            />
            Bỏ qua hoa/thường
          </label>
          <label className="flex items-center gap-1.5 cursor-pointer">
            <input
              type="checkbox"
              checked={ignoreWhitespace}
              onChange={(e) => setIgnoreWhitespace(e.target.checked)}
            />
            Bỏ qua khoảng trắng
          </label>
          <label className="flex items-center gap-1.5 cursor-pointer">
            <input
              type="checkbox"
              checked={ignoreFormatting}
              onChange={(e) => setIgnoreFormatting(e.target.checked)}
            />
            Bỏ qua định dạng
          </label>
        </div>

        {error && (
          <div className="rounded-lg border border-red-200 bg-red-50 px-3 py-2 text-[11px] text-status-danger">
            {error}
          </div>
        )}

        {summary && (
          <div className="rounded-lg border border-blue-200 bg-blue-50/70 p-3 space-y-1">
            <div className="font-semibold text-blue-900">
              Kết quả đối chiếu chi tiết OOXML
            </div>
            <div className="grid grid-cols-2 gap-2 text-[11px] text-blue-800">
              <span>• Thêm mới: <strong>{summary.insertions}</strong></span>
              <span>• Xóa bỏ: <strong>{summary.deletions}</strong></span>
              <span>• Di chuyển: <strong>{summary.moves}</strong></span>
              <span>• Đổi định dạng: <strong>{summary.formatChanges}</strong></span>
            </div>
          </div>
        )}

        {textDiffPreview && (
          <div className="max-h-40 overflow-y-auto rounded-lg border border-slate-200 bg-slate-50 p-2.5 text-xs leading-relaxed whitespace-pre-wrap">
            {textDiffPreview.chunks.map((ch, idx) => {
              if (ch.kind === "keep") {
                const range = ch.left ?? ch.right;
                const src = ch.left ? textDiffPreview.left : textDiffPreview.right;
                return (
                  <span key={idx}>
                    {range ? src.slice(range[0], range[1]) : ""}
                  </span>
                );
              }
              if (ch.kind === "del") {
                return (
                  <del key={idx} className="text-red-700 bg-red-100 line-through">
                    {ch.left ? textDiffPreview.left.slice(ch.left[0], ch.left[1]) : ""}
                  </del>
                );
              }
              return (
                <ins key={idx} className="text-blue-700 bg-blue-100 underline">
                  {ch.right ? textDiffPreview.right.slice(ch.right[0], ch.right[1]) : ""}
                </ins>
              );
            })}
          </div>
        )}
      </div>
    </Modal>
  );
}
