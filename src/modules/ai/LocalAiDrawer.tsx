import {
  Bot,
  FileSearch,
  FileText,
  Sparkles,
  Table2,
  X,
} from "lucide-react";
import { Badge } from "@/components/ui/Badge";
import { Button } from "@/components/ui/Button";
import { useAppStore } from "@/store/useAppStore";

export function LocalAiDrawer() {
  const setAiDrawerOpen = useAppStore((s) => s.setAiDrawerOpen);

  return (
    <aside className="no-print w-80 max-w-[92vw] shrink-0 bg-white border-l border-workspace-border flex flex-col min-h-0 shadow-lg z-30">
      <div className="h-14 shrink-0 px-4 border-b border-workspace-border flex items-center justify-between gap-2">
        <div className="flex items-center gap-2 min-w-0">
          <div className="w-8 h-8 rounded-lg bg-blue-50 text-workspace-primary flex items-center justify-center shrink-0">
            <Bot className="w-4 h-4" />
          </div>
          <div className="min-w-0">
            <div className="text-sm font-semibold text-workspace-ink truncate">
              Trợ lý AI
            </div>
            <div className="text-[10.5px] text-workspace-muted">
              Sẽ có ở bản cập nhật sau
            </div>
          </div>
        </div>
        <button
          type="button"
          title="Đóng"
          onClick={() => setAiDrawerOpen(false)}
          className="w-7 h-7 rounded-md flex items-center justify-center text-workspace-muted hover:bg-slate-100 hover:text-workspace-ink"
        >
          <X className="w-4 h-4" />
        </button>
      </div>

      <div className="flex-1 overflow-y-auto p-5 flex flex-col gap-5">
        <div className="rounded-xl border border-blue-200 bg-blue-50/60 p-4 space-y-2.5 text-center">
          <div className="mx-auto w-11 h-11 rounded-2xl bg-white border border-blue-200 flex items-center justify-center text-workspace-primary shadow-sm">
            <Sparkles className="w-5 h-5" />
          </div>
          <div>
            <Badge variant="primary">Sắp ra mắt</Badge>
          </div>
          <h3 className="text-sm font-semibold text-workspace-ink">
            Trợ lý AI sẽ có ở phiên bản tiếp theo
          </h3>
          <p className="text-xs text-workspace-muted leading-relaxed">
            Tính năng đang được hoàn thiện để hỗ trợ trực tiếp trong cả 3 ứng dụng của VN-Office.
          </p>
        </div>

        <div className="space-y-2.5 text-xs">
          <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-400">
            Dự kiến hỗ trợ
          </div>
          <div className="flex items-start gap-2.5 p-3 rounded-lg border border-slate-200 bg-slate-50/60">
            <FileText className="w-4 h-4 text-blue-600 shrink-0 mt-0.5" />
            <div>
              <div className="font-semibold text-workspace-ink">Soạn thảo văn bản</div>
              <p className="text-workspace-muted mt-0.5 leading-relaxed">
                Lập dàn ý báo cáo, viết lại đoạn văn và soát lỗi chính tả.
              </p>
            </div>
          </div>
          <div className="flex items-start gap-2.5 p-3 rounded-lg border border-slate-200 bg-slate-50/60">
            <Table2 className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5" />
            <div>
              <div className="font-semibold text-workspace-ink">Bảng tính</div>
              <p className="text-workspace-muted mt-0.5 leading-relaxed">
                Gợi ý và tự động điền công thức tính toán, tạo bảng mẫu nhanh.
              </p>
            </div>
          </div>
          <div className="flex items-start gap-2.5 p-3 rounded-lg border border-slate-200 bg-slate-50/60">
            <FileSearch className="w-4 h-4 text-rose-600 shrink-0 mt-0.5" />
            <div>
              <div className="font-semibold text-workspace-ink">Tài liệu PDF</div>
              <p className="text-workspace-muted mt-0.5 leading-relaxed">
                Tóm tắt nội dung, rút trích số liệu và ghi chú ý chính.
              </p>
            </div>
          </div>
        </div>
      </div>

      <div className="shrink-0 p-3 border-t border-workspace-border">
        <Button
          variant="secondary"
          size="sm"
          className="w-full"
          onClick={() => setAiDrawerOpen(false)}
        >
          Đóng bảng này
        </Button>
      </div>
    </aside>
  );
}

export default LocalAiDrawer;
