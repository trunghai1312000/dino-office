import { FolderOpen, Plus, Table2 } from "lucide-react";
import { Badge } from "@/components/ui/Badge";
import { Button } from "@/components/ui/Button";
import { EmptyState } from "@/components/ui/EmptyState";
import { formatFileSize } from "@/services/fileService";
import { useAppStore } from "@/store/useAppStore";

const COLUMNS = ["A", "B", "C", "D", "E", "F", "G", "H"];
const ROWS = Array.from({ length: 18 }, (_, i) => i + 1);

const SAMPLE_HEADERS = [
  "STT",
  "Nội dung hạng mục",
  "Đơn vị tính",
  "Số lượng",
  "Đơn giá (VNĐ)",
  "Thành tiền (VNĐ)",
  "Ghi chú",
  "",
];

export default function XlsxModule() {
  const openTabs = useAppStore((s) => s.openTabs);
  const activeTabId = useAppStore((s) => s.activeTabId);
  const openFromDisk = useAppStore((s) => s.openFromDisk);
  const createNewDocument = useAppStore((s) => s.createNewDocument);

  const activeTab =
    openTabs.find((t) => t.id === activeTabId && t.moduleType === "xlsx") ??
    openTabs.find((t) => t.moduleType === "xlsx") ??
    null;

  if (!activeTab) {
    return (
      <div className="flex-1 flex items-center justify-center p-8">
        <EmptyState
          className="max-w-lg w-full"
          icon={<Table2 className="w-6 h-6" />}
          title="Chưa có bảng tính nào đang mở"
          description="Mở tệp .xlsx từ máy tính hoặc tạo bảng tính mới. Hỗ trợ nhiều sheet và công thức văn phòng ở Phase 4."
          action={
            <>
              <Button
                variant="primary"
                size="sm"
                icon={<FolderOpen className="w-4 h-4" />}
                onClick={() => void openFromDisk()}
              >
                Mở tệp .xlsx
              </Button>
              <Button
                variant="secondary"
                size="sm"
                icon={<Plus className="w-4 h-4" />}
                onClick={() => createNewDocument("xlsx")}
              >
                Tạo bảng tính mới
              </Button>
            </>
          }
        />
      </div>
    );
  }

  return (
    <div className="flex-1 flex flex-col min-h-0 bg-white">
      {/* Formula bar + Phase badge */}
      <div className="shrink-0 h-10 border-b border-workspace-border bg-slate-50 px-3 flex items-center gap-2.5 text-xs">
        <div className="h-6 px-2.5 rounded border border-workspace-border bg-white font-semibold text-workspace-ink flex items-center shrink-0">
          A1
        </div>
        <span className="font-mono text-slate-400 select-none">fx</span>
        <div className="flex-1 h-6 px-2.5 rounded border border-workspace-border bg-white flex items-center text-workspace-muted truncate">
          {activeTab.filePath
            ? `${activeTab.title} (${formatFileSize(activeTab.sizeBytes)})`
            : activeTab.templateId === "xlsx-du-toan"
              ? "=SUM(F2:F10)"
              : "Khung bảng tính sẵn sàng tích hợp SheetJS / Univer ở Phase 4"}
        </div>
        <Badge variant="xlsx">Phase 4</Badge>
      </div>

      {/* Edge-to-edge Grid Frame */}
      <div className="flex-1 overflow-auto">
        <table className="w-full border-collapse table-fixed min-w-[880px]">
          <thead className="sticky top-0 z-10 bg-slate-100">
            <tr>
              <th className="w-11 h-7 border border-slate-200 text-[11px] font-medium text-slate-400 bg-slate-100" />
              {COLUMNS.map((col) => (
                <th
                  key={col}
                  className="h-7 border border-slate-200 text-[11px] font-semibold text-workspace-muted bg-slate-100"
                >
                  {col}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {ROWS.map((row) => (
              <tr key={row}>
                <td className="h-7 border border-slate-200 bg-slate-50 text-center text-[11px] text-slate-400 tabular-nums select-none">
                  {row}
                </td>
                {COLUMNS.map((col, colIdx) => {
                  const isSampleHeader =
                    row === 1 && activeTab.templateId === "xlsx-du-toan";
                  return (
                    <td
                      key={`${col}${row}`}
                      className={`h-7 px-2 border border-slate-200 text-xs truncate ${
                        isSampleHeader
                          ? "bg-emerald-50/70 font-semibold text-emerald-900"
                          : "bg-white text-workspace-muted"
                      }`}
                    >
                      {isSampleHeader ? SAMPLE_HEADERS[colIdx] : ""}
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>

      {/* Bottom Sheet Tabs */}
      <div className="shrink-0 h-9 border-t border-workspace-border bg-slate-50 px-3 flex items-center justify-between gap-3 text-xs">
        <div className="flex items-center gap-1">
          <div className="h-7 px-3 rounded-t-md bg-white border border-b-0 border-workspace-border font-semibold text-emerald-700 flex items-center">
            Sheet1
          </div>
          <div className="h-7 px-3 text-workspace-muted flex items-center">
            Sheet2
          </div>
        </div>
        <span className="text-[11px] text-workspace-muted truncate">
          {activeTab.filePath || "Bản nháp chưa lưu · Hỗ trợ .xlsx sẽ hoàn thiện ở Phase 4"}
        </span>
      </div>
    </div>
  );
}
