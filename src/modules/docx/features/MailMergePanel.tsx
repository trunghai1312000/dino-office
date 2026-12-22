import DOMPurify from "dompurify";
import { useRef, useState } from "react";
import {
  ChevronLeft,
  ChevronRight,
  Download,
  Eye,
  FileArchive,
  Mail,
  Plus,
  Trash2,
  Upload,
  X,
} from "lucide-react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";
import {
  DEFAULT_SAMPLE_MERGE_DATA,
  parseSpreadsheetFileToMergeData,
  substituteMergeFieldsInHtml,
  type MergeData,
} from "@/modules/docx/features/mailMergeEngine";

interface MailMergePanelProps {
  open: boolean;
  data: MergeData;
  getTemplateHtml: () => string;
  onChangeData: (next: MergeData) => void;
  onInsertField: (fieldName: string) => void;
  onExportCombinedDocx: (data: MergeData) => Promise<void>;
  onExportBatchZip: (data: MergeData, fileNamePattern: string) => Promise<void>;
  onClose: () => void;
}

export function MailMergePanel({
  open,
  data,
  getTemplateHtml,
  onChangeData,
  onInsertField,
  onExportCombinedDocx,
  onExportBatchZip,
  onClose,
}: MailMergePanelProps) {
  const [recordIdx, setRecordIdx] = useState(0);
  const [filePattern, setFilePattern] = useState("");
  const [previewOpen, setPreviewOpen] = useState(false);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  if (!open) return null;

  const safeIdx = Math.min(Math.max(0, recordIdx), Math.max(0, data.records.length - 1));
  const activeRecord = data.records[safeIdx];

  const handleImportFile = async (file: File | undefined) => {
    if (!file) return;
    setError(null);
    try {
      const parsed = await parseSpreadsheetFileToMergeData(file);
      if (parsed.fields.length === 0) {
        setError("Tệp không có dữ liệu hoặc thiếu dòng tiêu đề cột.");
        return;
      }
      onChangeData(parsed);
      setRecordIdx(0);
    } catch (err) {
      setError(
        err instanceof Error
          ? `Không đọc được danh sách: ${err.message}`
          : "Không đọc được danh sách."
      );
    }
  };

  const handleAddBlankRow = () => {
    if (data.fields.length === 0) return;
    const blank: Record<string, string> = {};
    for (const f of data.fields) blank[f] = "";
    onChangeData({ fields: data.fields, records: [...data.records, blank] });
    setRecordIdx(data.records.length);
  };

  const handleRemoveRow = (idx: number) => {
    const next = data.records.filter((_, i) => i !== idx);
    onChangeData({ fields: data.fields, records: next });
    setRecordIdx((prev) => Math.max(0, Math.min(prev, next.length - 1)));
  };

  const previewHtml = previewOpen && activeRecord
    ? DOMPurify.sanitize(substituteMergeFieldsInHtml(getTemplateHtml(), activeRecord), {
        USE_PROFILES: { html: true },
        FORBID_TAGS: ["style", "form", "input", "button"],
      })
    : "";

  return (
    <>
      <aside className="no-print w-80 shrink-0 bg-white border-l border-workspace-border flex flex-col min-h-0">
        <div className="h-10 shrink-0 px-3 border-b border-workspace-border flex items-center justify-between gap-2">
          <div className="flex items-center gap-1.5 text-xs font-semibold text-workspace-ink">
            <Mail className="w-3.5 h-3.5 text-workspace-primary" />
            <span>Trộn thư ({data.records.length} bản ghi)</span>
          </div>
          <button
            type="button"
            onClick={onClose}
            title="Đóng bảng trộn thư"
            className="w-6 h-6 rounded flex items-center justify-center text-workspace-muted hover:bg-slate-100"
          >
            <X className="w-3.5 h-3.5" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto p-3 space-y-3 bg-slate-50/50 text-xs">
          {/* Step 1: Data Source */}
          <div className="rounded-lg border border-slate-200 bg-white p-2.5 space-y-2">
            <div className="font-semibold text-workspace-ink">1. Nguồn dữ liệu</div>
            <input
              ref={fileInputRef}
              type="file"
              accept=".csv,.tsv,.xlsx,.xls"
              className="hidden"
              onChange={(e) => {
                void handleImportFile(e.target.files?.[0]);
                e.target.value = "";
              }}
            />
            <div className="flex gap-1.5">
              <Button
                variant="secondary"
                size="sm"
                className="flex-1"
                icon={<Upload className="w-3 h-3" />}
                onClick={() => fileInputRef.current?.click()}
              >
                Nhập CSV/XLSX
              </Button>
              <Button
                variant="ghost"
                size="sm"
                onClick={() => {
                  onChangeData(DEFAULT_SAMPLE_MERGE_DATA);
                  setRecordIdx(0);
                  setError(null);
                }}
              >
                Dùng mẫu
              </Button>
            </div>
            {error && (
              <div className="text-[11px] text-status-danger bg-red-50 border border-red-200 rounded px-2 py-1">
                {error}
              </div>
            )}
          </div>

          {/* Step 2: Insert Merge Fields */}
          {data.fields.length > 0 && (
            <div className="rounded-lg border border-slate-200 bg-white p-2.5 space-y-2">
              <div className="font-semibold text-workspace-ink">
                2. Chèn trường trộn vào tài liệu
              </div>
              <div className="flex flex-wrap gap-1.5">
                {data.fields.map((field) => (
                  <button
                    key={field}
                    type="button"
                    onClick={() => onInsertField(field)}
                    className="px-2 py-1 rounded border border-blue-200 bg-blue-50 hover:bg-blue-100 text-blue-700 text-[11px] font-medium"
                  >
                    «{field}»
                  </button>
                ))}
              </div>
            </div>
          )}

          {/* Step 3: Record Navigation & Preview */}
          {data.records.length > 0 && activeRecord && (
            <div className="rounded-lg border border-slate-200 bg-white p-2.5 space-y-2">
              <div className="flex items-center justify-between gap-2">
                <span className="font-semibold text-workspace-ink">
                  3. Danh sách ({safeIdx + 1}/{data.records.length})
                </span>
                <div className="flex items-center gap-0.5">
                  <button
                    type="button"
                    disabled={safeIdx <= 0}
                    onClick={() => setRecordIdx((i) => Math.max(0, i - 1))}
                    className="p-1 rounded border border-slate-200 disabled:opacity-40 hover:bg-slate-50"
                  >
                    <ChevronLeft className="w-3 h-3" />
                  </button>
                  <button
                    type="button"
                    disabled={safeIdx >= data.records.length - 1}
                    onClick={() =>
                      setRecordIdx((i) => Math.min(data.records.length - 1, i + 1))
                    }
                    className="p-1 rounded border border-slate-200 disabled:opacity-40 hover:bg-slate-50"
                  >
                    <ChevronRight className="w-3 h-3" />
                  </button>
                  <button
                    type="button"
                    title="Thêm dòng"
                    onClick={handleAddBlankRow}
                    className="p-1 rounded border border-slate-200 hover:bg-blue-50 text-blue-700"
                  >
                    <Plus className="w-3 h-3" />
                  </button>
                  <button
                    type="button"
                    title="Xóa dòng này"
                    onClick={() => handleRemoveRow(safeIdx)}
                    className="p-1 rounded border border-slate-200 hover:bg-red-50 text-slate-500 hover:text-status-danger"
                  >
                    <Trash2 className="w-3 h-3" />
                  </button>
                </div>
              </div>

              <div className="space-y-1.5">
                {data.fields.map((field) => (
                  <label key={field} className="block">
                    <span className="text-[10px] text-slate-500">{field}</span>
                    <input
                      type="text"
                      value={activeRecord[field] ?? ""}
                      onChange={(e) => {
                        const nextRecs = data.records.map((r, i) =>
                          i === safeIdx ? { ...r, [field]: e.target.value } : r
                        );
                        onChangeData({ fields: data.fields, records: nextRecs });
                      }}
                      className="w-full h-7 px-2 rounded border border-slate-200 text-[11px]"
                    />
                  </label>
                ))}
              </div>

              <Button
                variant="secondary"
                size="sm"
                className="w-full"
                icon={<Eye className="w-3.5 h-3.5" />}
                onClick={() => setPreviewOpen(true)}
              >
                Xem trước bản ghi #{safeIdx + 1}
              </Button>
            </div>
          )}

          {/* Step 4: Batch Export */}
          {data.records.length > 0 && (
            <div className="rounded-lg border border-slate-200 bg-white p-2.5 space-y-2">
              <div className="font-semibold text-workspace-ink">4. Xuất hàng loạt</div>
              <input
                type="text"
                value={filePattern}
                onChange={(e) => setFilePattern(e.target.value)}
                placeholder={`Mẫu tên tệp (VD: GiayMoi_{${data.fields[0] ?? "HoTen"}})`}
                className="w-full h-7 px-2 rounded border border-slate-200 text-[11px]"
              />
              <Button
                variant="primary"
                size="sm"
                className="w-full"
                disabled={busy}
                icon={<Download className="w-3.5 h-3.5" />}
                onClick={async () => {
                  setBusy(true);
                  try {
                    await onExportCombinedDocx(data);
                  } finally {
                    setBusy(false);
                  }
                }}
              >
                Xuất 1 tệp .docx gộp ({data.records.length} trang)
              </Button>
              <Button
                variant="secondary"
                size="sm"
                className="w-full"
                disabled={busy}
                icon={<FileArchive className="w-3.5 h-3.5" />}
                onClick={async () => {
                  setBusy(true);
                  try {
                    await onExportBatchZip(data, filePattern);
                  } finally {
                    setBusy(false);
                  }
                }}
              >
                Xuất từng tệp .docx (.zip)
              </Button>
            </div>
          )}
        </div>
      </aside>

      <Modal
        open={previewOpen}
        title={`Xem trước bản ghi ${safeIdx + 1} / ${data.records.length}`}
        onClose={() => setPreviewOpen(false)}
        footer={
          <Button variant="primary" size="sm" onClick={() => setPreviewOpen(false)}>
            Đóng
          </Button>
        }
      >
        <div
          className="max-h-96 overflow-y-auto rounded-lg border border-slate-200 bg-white p-4 text-sm leading-relaxed"
          dangerouslySetInnerHTML={{ __html: previewHtml }}
        />
      </Modal>
    </>
  );
}
