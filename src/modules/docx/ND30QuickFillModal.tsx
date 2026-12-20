import { useEffect, useState } from "react";
import { LayoutTemplate } from "lucide-react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";
import {
  ND30_TEMPLATE_OPTIONS,
  buildNd30Html,
  getDefaultNd30Fields,
  type Nd30FormFields,
  type Nd30TemplateKind,
} from "@/modules/docx/nd30Builder";

interface ND30QuickFillModalProps {
  open: boolean;
  initialKind?: Nd30TemplateKind;
  onClose: () => void;
  onApply: (html: string, templateTitle: string) => void;
}

export function ND30QuickFillModal({
  open,
  initialKind,
  onClose,
  onApply,
}: ND30QuickFillModalProps) {
  const [kind, setKind] = useState<Nd30TemplateKind>(
    initialKind ?? "nd30-cong-van"
  );
  const [fields, setFields] = useState<Nd30FormFields>(() =>
    getDefaultNd30Fields(initialKind ?? "nd30-cong-van")
  );

  useEffect(() => {
    if (open && initialKind) {
      setKind(initialKind);
      setFields(getDefaultNd30Fields(initialKind));
    }
  }, [open, initialKind]);

  const handleSelectKind = (nextKind: Nd30TemplateKind) => {
    setKind(nextKind);
    setFields(getDefaultNd30Fields(nextKind));
  };

  const updateField = <K extends keyof Nd30FormFields>(
    key: K,
    value: Nd30FormFields[K]
  ) => {
    setFields((prev) => ({ ...prev, [key]: value }));
  };

  const handleSubmit = () => {
    const html = buildNd30Html(kind, fields);
    const label =
      ND30_TEMPLATE_OPTIONS.find((opt) => opt.kind === kind)?.label ??
      "Văn bản NĐ30";
    onApply(html, label);
    onClose();
  };

  return (
    <Modal
      open={open}
      title="Chèn nhanh mẫu Nghị định 30/2020/NĐ-CP"
      description="Điền nhanh thông tin đầu mục văn bản. Nội dung hiện tại trong trang sẽ được thay thế bằng biểu mẫu mới."
      onClose={onClose}
      footer={
        <>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            icon={<LayoutTemplate className="w-3.5 h-3.5" />}
            onClick={handleSubmit}
          >
            Áp dụng mẫu NĐ30
          </Button>
        </>
      }
    >
      <div className="flex flex-col gap-3 max-h-[60vh] overflow-y-auto pr-1">
        {/* Template Kind */}
        <div className="flex flex-col gap-1">
          <label
            htmlFor="nd30-kind"
            className="text-xs font-semibold text-workspace-ink"
          >
            Loại văn bản hành chính
          </label>
          <select
            id="nd30-kind"
            value={kind}
            onChange={(e) => handleSelectKind(e.target.value as Nd30TemplateKind)}
            className="h-9 px-2.5 rounded-lg bg-white border border-workspace-border text-xs font-medium text-workspace-ink focus:outline-none focus:ring-2 focus:ring-workspace-primary/25"
          >
            {ND30_TEMPLATE_OPTIONS.map((opt) => (
              <option key={opt.kind} value={opt.kind}>
                {opt.label}
              </option>
            ))}
          </select>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
          <label className="flex flex-col gap-1 text-xs">
            <span className="font-medium text-workspace-muted">Cơ quan chủ quản</span>
            <input
              type="text"
              value={fields.governingOrg}
              onChange={(e) => updateField("governingOrg", e.target.value)}
              className="h-8 px-2.5 rounded-lg border border-workspace-border text-xs text-workspace-ink focus:outline-none focus:ring-2 focus:ring-workspace-primary/25"
            />
          </label>
          <label className="flex flex-col gap-1 text-xs">
            <span className="font-medium text-workspace-muted">Cơ quan ban hành</span>
            <input
              type="text"
              value={fields.issuingOrg}
              onChange={(e) => updateField("issuingOrg", e.target.value)}
              className="h-8 px-2.5 rounded-lg border border-workspace-border text-xs text-workspace-ink focus:outline-none focus:ring-2 focus:ring-workspace-primary/25"
            />
          </label>
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
          <label className="flex flex-col gap-1 text-xs">
            <span className="font-medium text-workspace-muted">Số / Ký hiệu</span>
            <input
              type="text"
              value={fields.docNumber}
              onChange={(e) => updateField("docNumber", e.target.value)}
              className="h-8 px-2.5 rounded-lg border border-workspace-border text-xs text-workspace-ink focus:outline-none focus:ring-2 focus:ring-workspace-primary/25"
            />
          </label>
          <label className="flex flex-col gap-1 text-xs">
            <span className="font-medium text-workspace-muted">Địa danh</span>
            <input
              type="text"
              value={fields.location}
              onChange={(e) => updateField("location", e.target.value)}
              className="h-8 px-2.5 rounded-lg border border-workspace-border text-xs text-workspace-ink focus:outline-none focus:ring-2 focus:ring-workspace-primary/25"
            />
          </label>
          <label className="flex flex-col gap-1 text-xs">
            <span className="font-medium text-workspace-muted">Ngày tháng</span>
            <input
              type="text"
              value={fields.dateStr}
              onChange={(e) => updateField("dateStr", e.target.value)}
              className="h-8 px-2.5 rounded-lg border border-workspace-border text-xs text-workspace-ink focus:outline-none focus:ring-2 focus:ring-workspace-primary/25"
            />
          </label>
        </div>

        <label className="flex flex-col gap-1 text-xs">
          <span className="font-medium text-workspace-muted">Trích yếu / Về việc</span>
          <input
            type="text"
            value={fields.subject}
            onChange={(e) => updateField("subject", e.target.value)}
            className="h-8 px-2.5 rounded-lg border border-workspace-border text-xs text-workspace-ink focus:outline-none focus:ring-2 focus:ring-workspace-primary/25"
          />
        </label>

        <label className="flex flex-col gap-1 text-xs">
          <span className="font-medium text-workspace-muted">Kính gửi / Đối tượng áp dụng</span>
          <input
            type="text"
            value={fields.recipient}
            onChange={(e) => updateField("recipient", e.target.value)}
            className="h-8 px-2.5 rounded-lg border border-workspace-border text-xs text-workspace-ink focus:outline-none focus:ring-2 focus:ring-workspace-primary/25"
          />
        </label>

        <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
          <label className="flex flex-col gap-1 text-xs">
            <span className="font-medium text-workspace-muted">Chức vụ người ký</span>
            <input
              type="text"
              value={fields.signerTitle}
              onChange={(e) => updateField("signerTitle", e.target.value)}
              className="h-8 px-2.5 rounded-lg border border-workspace-border text-xs text-workspace-ink focus:outline-none focus:ring-2 focus:ring-workspace-primary/25"
            />
          </label>
          <label className="flex flex-col gap-1 text-xs">
            <span className="font-medium text-workspace-muted">Họ tên người ký</span>
            <input
              type="text"
              value={fields.signerName}
              onChange={(e) => updateField("signerName", e.target.value)}
              className="h-8 px-2.5 rounded-lg border border-workspace-border text-xs text-workspace-ink focus:outline-none focus:ring-2 focus:ring-workspace-primary/25"
            />
          </label>
        </div>

        <label className="flex flex-col gap-1 text-xs">
          <span className="font-medium text-workspace-muted">Nơi nhận (mỗi dòng 1 mục)</span>
          <textarea
            rows={2}
            value={fields.recipientsList}
            onChange={(e) => updateField("recipientsList", e.target.value)}
            className="px-2.5 py-1.5 rounded-lg border border-workspace-border text-xs text-workspace-ink focus:outline-none focus:ring-2 focus:ring-workspace-primary/25"
          />
        </label>
      </div>
    </Modal>
  );
}
