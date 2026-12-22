import { useEffect, useState } from "react";
import { Check } from "lucide-react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";
import type {
  DocxDocumentConfig,
  PageNumberAlign,
  PageNumberFormat,
  PageNumberPosition,
} from "@/modules/docx/types";

interface HeaderFooterModalProps {
  open: boolean;
  config: DocxDocumentConfig;
  onClose: () => void;
  onApply: (partial: Partial<DocxDocumentConfig>) => void;
}

export function HeaderFooterModal({
  open,
  config,
  onClose,
  onApply,
}: HeaderFooterModalProps) {
  const [headerText, setHeaderText] = useState(config.headerText);
  const [footerText, setFooterText] = useState(config.footerText);
  const [pageNumberEnabled, setPageNumberEnabled] = useState(
    config.pageNumberEnabled
  );
  const [pageNumberPosition, setPageNumberPosition] =
    useState<PageNumberPosition>(config.pageNumberPosition);
  const [pageNumberAlign, setPageNumberAlign] = useState<PageNumberAlign>(
    config.pageNumberAlign
  );
  const [pageNumberFormat, setPageNumberFormat] = useState<PageNumberFormat>(
    config.pageNumberFormat
  );
  const [differentFirstPage, setDifferentFirstPage] = useState(
    config.differentFirstPage
  );
  const [differentOddEven, setDifferentOddEven] = useState(
    Boolean(config.differentOddEven)
  );
  const [headerFirstText, setHeaderFirstText] = useState(
    config.headerFirstText ?? ""
  );
  const [footerFirstText, setFooterFirstText] = useState(
    config.footerFirstText ?? ""
  );
  const [headerEvenText, setHeaderEvenText] = useState(
    config.headerEvenText ?? ""
  );
  const [footerEvenText, setFooterEvenText] = useState(
    config.footerEvenText ?? ""
  );

  useEffect(() => {
    if (!open) return;
    setHeaderText(config.headerText);
    setFooterText(config.footerText);
    setPageNumberEnabled(config.pageNumberEnabled);
    setPageNumberPosition(config.pageNumberPosition);
    setPageNumberAlign(config.pageNumberAlign);
    setPageNumberFormat(config.pageNumberFormat);
    setDifferentFirstPage(config.differentFirstPage);
    setDifferentOddEven(Boolean(config.differentOddEven));
    setHeaderFirstText(config.headerFirstText ?? "");
    setFooterFirstText(config.footerFirstText ?? "");
    setHeaderEvenText(config.headerEvenText ?? "");
    setFooterEvenText(config.footerEvenText ?? "");
  }, [open, config]);

  return (
    <Modal
      open={open}
      title="Đầu trang, Chân trang & Số trang"
      description="Tự động hiển thị trên các trang phân tách và đồng bộ khi xuất .docx (Word Header/Footer)."
      onClose={onClose}
      footer={
        <>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            icon={<Check className="w-3.5 h-3.5" />}
            onClick={() => {
              onApply({
                headerText: headerText.trim(),
                footerText: footerText.trim(),
                pageNumberEnabled,
                pageNumberPosition,
                pageNumberAlign,
                pageNumberFormat,
                differentFirstPage,
                differentOddEven,
                headerFirstText: headerFirstText.trim(),
                footerFirstText: footerFirstText.trim(),
                headerEvenText: headerEvenText.trim(),
                footerEvenText: footerEvenText.trim(),
              });
              onClose();
            }}
          >
            Áp dụng
          </Button>
        </>
      }
    >
      <div className="flex flex-col gap-3 text-xs">
        <label className="flex flex-col gap-1">
          <span className="font-medium text-workspace-muted">Nội dung Đầu trang (Header)</span>
          <input
            type="text"
            value={headerText}
            onChange={(e) => setHeaderText(e.target.value)}
            placeholder="Ví dụ: Tên đơn vị — Tiêu đề văn bản"
            className="h-8 px-2.5 rounded-lg border border-workspace-border"
          />
        </label>

        <label className="flex flex-col gap-1">
          <span className="font-medium text-workspace-muted">Nội dung Chân trang (Footer)</span>
          <input
            type="text"
            value={footerText}
            onChange={(e) => setFooterText(e.target.value)}
            placeholder="Ví dụ: VN-Office"
            className="h-8 px-2.5 rounded-lg border border-workspace-border"
          />
        </label>

        <div className="pt-1 border-t border-slate-100 flex flex-col gap-2.5">
          <label className="flex items-center gap-2 cursor-pointer">
            <input
              type="checkbox"
              checked={pageNumberEnabled}
              onChange={(e) => setPageNumberEnabled(e.target.checked)}
              className="accent-workspace-primary"
            />
            <span className="font-semibold text-workspace-ink">
              Bật đánh số trang tự động
            </span>
          </label>

          {pageNumberEnabled && (
            <div className="grid grid-cols-3 gap-2">
              <label className="flex flex-col gap-1">
                <span className="text-workspace-muted">Vị trí</span>
                <select
                  value={pageNumberPosition}
                  onChange={(e) =>
                    setPageNumberPosition(e.target.value as PageNumberPosition)
                  }
                  className="h-8 px-1.5 rounded-lg border border-workspace-border bg-white"
                >
                  <option value="bottom">Cuối trang</option>
                  <option value="top">Đầu trang</option>
                </select>
              </label>
              <label className="flex flex-col gap-1">
                <span className="text-workspace-muted">Căn lề</span>
                <select
                  value={pageNumberAlign}
                  onChange={(e) =>
                    setPageNumberAlign(e.target.value as PageNumberAlign)
                  }
                  className="h-8 px-1.5 rounded-lg border border-workspace-border bg-white"
                >
                  <option value="left">Trái</option>
                  <option value="center">Giữa</option>
                  <option value="right">Phải</option>
                </select>
              </label>
              <label className="flex flex-col gap-1">
                <span className="text-workspace-muted">Định dạng</span>
                <select
                  value={pageNumberFormat}
                  onChange={(e) =>
                    setPageNumberFormat(e.target.value as PageNumberFormat)
                  }
                  className="h-8 px-1.5 rounded-lg border border-workspace-border bg-white"
                >
                  <option value="number">1, 2, 3</option>
                  <option value="page-of-total">Trang 1 / N</option>
                </select>
              </label>
            </div>
          )}

          <label className="flex items-center gap-2 cursor-pointer">
            <input
              type="checkbox"
              checked={differentFirstPage}
              onChange={(e) => setDifferentFirstPage(e.target.checked)}
              className="accent-workspace-primary"
            />
            <span className="text-workspace-ink">
              Trang đầu tiên khác (First Page Different)
            </span>
          </label>

          {differentFirstPage && (
            <div className="grid grid-cols-2 gap-2 pl-5">
              <input
                type="text"
                value={headerFirstText}
                onChange={(e) => setHeaderFirstText(e.target.value)}
                placeholder="Đầu trang 1..."
                className="h-7 px-2 rounded border border-workspace-border"
              />
              <input
                type="text"
                value={footerFirstText}
                onChange={(e) => setFooterFirstText(e.target.value)}
                placeholder="Chân trang 1..."
                className="h-7 px-2 rounded border border-workspace-border"
              />
            </div>
          )}

          <label className="flex items-center gap-2 cursor-pointer">
            <input
              type="checkbox"
              checked={differentOddEven}
              onChange={(e) => setDifferentOddEven(e.target.checked)}
              className="accent-workspace-primary"
            />
            <span className="text-workspace-ink">
              Trang chẵn / lẻ khác nhau (Odd &amp; Even Pages)
            </span>
          </label>

          {differentOddEven && (
            <div className="grid grid-cols-2 gap-2 pl-5">
              <input
                type="text"
                value={headerEvenText}
                onChange={(e) => setHeaderEvenText(e.target.value)}
                placeholder="Đầu trang chẵn..."
                className="h-7 px-2 rounded border border-workspace-border"
              />
              <input
                type="text"
                value={footerEvenText}
                onChange={(e) => setFooterEvenText(e.target.value)}
                placeholder="Chân trang chẵn..."
                className="h-7 px-2 rounded border border-workspace-border"
              />
            </div>
          )}
        </div>
      </div>
    </Modal>
  );
}
