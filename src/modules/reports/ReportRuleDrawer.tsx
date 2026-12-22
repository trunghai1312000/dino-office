import { useEffect, useRef, useState, type ChangeEvent } from "react";
import { createPortal } from "react-dom";
import {
  Bell,
  CalendarRange,
  FileText,
  FolderOpen,
  LayoutTemplate,
  Paperclip,
  Plus,
  Trash2,
  X,
} from "lucide-react";
import { Button } from "@/components/ui/Button";
import { useAppStore } from "@/store/useAppStore";
import {
  RECURRENCE_LABELS,
  WEEKDAY_NAMES_VI,
  WEEKEND_SHIFT_LABELS,
  toIsoDate,
} from "@/modules/reports/reportDateUtils";
import {
  CATEGORY_COLOR_PRESETS,
  type AttachmentStorageMode,
  type ReportAttachment,
  type ReportAttachmentRole,
  type ReportCategory,
  type ReportPriority,
  type ReportRecurrenceType,
  type ReportRule,
  type SaveReportRuleInput,
  type WeekendShiftPolicy,
} from "@/modules/reports/types";

const ROLE_LABELS: Record<ReportAttachmentRole, string> = {
  reference: "Văn bản căn cứ",
  template: "Biểu mẫu",
  output: "Sản phẩm",
};

const PRESET_REMIND_DAYS = [14, 7, 5, 3, 2, 1, 0];

interface ReportRuleDrawerProps {
  open: boolean;
  editingRule: ReportRule | null;
  initialStartDate?: string;
  categories: ReportCategory[];
  onClose: () => void;
  onCreateCategory: (input: { name: string; color: string }) => Promise<ReportCategory>;
  onSaveRule: (input: SaveReportRuleInput) => Promise<void>;
}

interface FormErrors {
  title?: string;
  categoryId?: string;
  startDate?: string;
  endDate?: string;
  dueDayOfMonth?: string;
  customIntervalDays?: string;
  remindDays?: string;
}

export function ReportRuleDrawer({
  open,
  editingRule,
  initialStartDate,
  categories,
  onClose,
  onCreateCategory,
  onSaveRule,
}: ReportRuleDrawerProps) {
  const templates = useAppStore((s) => s.templates);
  const addToast = useAppStore((s) => s.addToast);

  // Group 1: General Info
  const [title, setTitle] = useState("");
  const [categoryId, setCategoryId] = useState("");
  const [recipient, setRecipient] = useState("");
  const [priority, setPriority] = useState<ReportPriority>("normal");
  const [notes, setNotes] = useState("");

  // Quick category creation
  const [showNewCat, setShowNewCat] = useState(false);
  const [newCatName, setNewCatName] = useState("");
  const [newCatColor, setNewCatColor] = useState<string>(CATEGORY_COLOR_PRESETS[0]);

  // Group 2: Attachments
  const [attachments, setAttachments] = useState<ReportAttachment[]>([]);
  const [attRole, setAttRole] = useState<ReportAttachmentRole>("reference");
  const [attStorage, setAttStorage] = useState<AttachmentStorageMode>("copied");
  const [selectedTemplateId, setSelectedTemplateId] = useState("");
  const fileInputRef = useRef<HTMLInputElement | null>(null);

  // Group 3: Recurrence
  const [recType, setRecType] = useState<ReportRecurrenceType>("monthly");
  const [useLastDayOfMonth, setUseLastDayOfMonth] = useState(false);
  const [dueDayOfMonth, setDueDayOfMonth] = useState("25");
  const [dayOfWeek, setDayOfWeek] = useState("5");
  const [customIntervalDays, setCustomIntervalDays] = useState("30");
  const [startDate, setStartDate] = useState(() => toIsoDate(new Date()));
  const [endDate, setEndDate] = useState("");
  const [weekendShift, setWeekendShift] = useState<WeekendShiftPolicy>("prev_friday");

  // Group 4: Reminders
  const [remindDays, setRemindDays] = useState<number[]>([7, 3, 1, 0]);
  const [customRemindDay, setCustomRemindDay] = useState("");
  const [remindTime, setRemindTime] = useState("08:30");

  const [errors, setErrors] = useState<FormErrors>({});
  const [submitting, setSubmitting] = useState(false);

  useEffect(() => {
    if (!open) return;
    setErrors({});
    setShowNewCat(false);
    setNewCatName("");
    setCustomRemindDay("");
    setSelectedTemplateId("");

    if (editingRule) {
      setTitle(editingRule.title);
      setCategoryId(editingRule.categoryId);
      setRecipient(editingRule.recipient);
      setPriority(editingRule.priority);
      setNotes(editingRule.notes);
      setAttachments(editingRule.attachments.map((a) => ({ ...a })));
      setRecType(editingRule.recurrence.type);
      setUseLastDayOfMonth(Boolean(editingRule.recurrence.useLastDayOfMonth));
      setDueDayOfMonth(String(editingRule.recurrence.dueDayOfMonth ?? 25));
      setDayOfWeek(String(editingRule.recurrence.dayOfWeek ?? 5));
      setCustomIntervalDays(String(editingRule.recurrence.customIntervalDays ?? 30));
      setStartDate(editingRule.recurrence.startDate);
      setEndDate(editingRule.recurrence.endDate ?? "");
      setWeekendShift(editingRule.recurrence.weekendShift);
      setRemindDays([...editingRule.remind_days]);
      setRemindTime(editingRule.remind_time || "08:30");
    } else {
      setTitle("");
      setCategoryId(categories[0]?.id ?? "");
      setRecipient("");
      setPriority("normal");
      setNotes("");
      setAttachments([]);
      setRecType("monthly");
      setUseLastDayOfMonth(false);
      setDueDayOfMonth("25");
      setDayOfWeek("5");
      setCustomIntervalDays("30");
      setStartDate(initialStartDate || toIsoDate(new Date()));
      setEndDate("");
      setWeekendShift("prev_friday");
      setRemindDays([7, 3, 1, 0]);
      setRemindTime("08:30");
    }
  }, [open, editingRule, initialStartDate, categories]);

  useEffect(() => {
    if (!open) return;
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "Escape") onClose();
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [open, onClose]);

  if (!open) return null;

  const handleQuickCreateCategory = async () => {
    if (!newCatName.trim()) {
      addToast("warning", "Vui lòng nhập tên loại báo cáo");
      return;
    }
    const created = await onCreateCategory({
      name: newCatName.trim(),
      color: newCatColor,
    });
    setCategoryId(created.id);
    setNewCatName("");
    setShowNewCat(false);
    setErrors((prev) => ({ ...prev, categoryId: undefined }));
  };

  const handleAddFromTemplate = () => {
    const tpl = templates.find((t) => t.id === selectedTemplateId);
    if (!tpl) return;
    const item: ReportAttachment = {
      id: `att-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      role: attRole,
      storage_mode: attStorage,
      name: tpl.title,
      path: `template://${tpl.id}`,
      sourceTemplateId: tpl.id,
      addedAt: new Date().toISOString(),
    };
    setAttachments((prev) => [...prev, item]);
    setSelectedTemplateId("");
  };

  const handlePickLocalFile = (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = "";
    if (!file) return;
    const item: ReportAttachment = {
      id: `att-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      role: attRole,
      storage_mode: attStorage,
      name: file.name,
      path: file.name,
      sizeBytes: file.size,
      addedAt: new Date().toISOString(),
    };
    setAttachments((prev) => [...prev, item]);
  };

  const toggleRemindDay = (day: number) => {
    setRemindDays((prev) =>
      prev.includes(day)
        ? prev.filter((d) => d !== day)
        : [...prev, day].sort((a, b) => b - a)
    );
  };

  const handleAddCustomRemindDay = () => {
    const parsed = Number.parseInt(customRemindDay, 10);
    if (Number.isNaN(parsed) || parsed < 0 || parsed > 365) {
      setErrors((prev) => ({
        ...prev,
        remindDays: "Mốc nhắc phải là số nguyên từ 0 đến 365 ngày.",
      }));
      return;
    }
    setErrors((prev) => ({ ...prev, remindDays: undefined }));
    setRemindDays((prev) =>
      prev.includes(parsed) ? prev : [...prev, parsed].sort((a, b) => b - a)
    );
    setCustomRemindDay("");
  };

  const validate = (): FormErrors => {
    const next: FormErrors = {};
    if (!title.trim()) next.title = "Vui lòng nhập tên đầu mục báo cáo.";
    if (!categoryId) next.categoryId = "Hãy chọn hoặc tạo nhanh một loại báo cáo.";
    if (!startDate) next.startDate = "Vui lòng chọn ngày bắt đầu.";
    if (endDate && startDate && endDate < startDate) {
      next.endDate = "Ngày kết thúc phải lớn hơn hoặc bằng ngày bắt đầu.";
    }
    if (
      (recType === "monthly" ||
        recType === "quarterly" ||
        recType === "semiannual" ||
        recType === "yearly") &&
      !useLastDayOfMonth
    ) {
      const dom = Number.parseInt(dueDayOfMonth, 10);
      if (Number.isNaN(dom) || dom < 1 || dom > 31) {
        next.dueDayOfMonth = "Ngày hạn phải từ 1 đến 31.";
      }
    }
    if (recType === "custom") {
      const interval = Number.parseInt(customIntervalDays, 10);
      if (Number.isNaN(interval) || interval < 1 || interval > 730) {
        next.customIntervalDays = "Số ngày lặp lại phải từ 1 đến 730.";
      }
    }
    return next;
  };

  const handleSubmit = async () => {
    const found = validate();
    setErrors(found);
    if (Object.keys(found).length > 0) return;

    setSubmitting(true);
    try {
      await onSaveRule({
        id: editingRule?.id,
        title: title.trim(),
        categoryId,
        recipient: recipient.trim(),
        priority,
        notes: notes.trim(),
        status: editingRule?.status ?? "active",
        recurrence: {
          type: recType,
          useLastDayOfMonth:
            recType === "weekly" || recType === "biweekly" || recType === "custom"
              ? false
              : useLastDayOfMonth,
          dueDayOfMonth:
            useLastDayOfMonth ||
            recType === "weekly" ||
            recType === "biweekly" ||
            recType === "custom"
              ? undefined
              : Number.parseInt(dueDayOfMonth, 10),
          dayOfWeek:
            recType === "weekly" || recType === "biweekly"
              ? Number.parseInt(dayOfWeek, 10)
              : undefined,
          customIntervalDays:
            recType === "custom"
              ? Number.parseInt(customIntervalDays, 10)
              : undefined,
          startDate,
          endDate: endDate || undefined,
          weekendShift,
        },
        remind_days: remindDays,
        remind_time: remindTime || "08:30",
        attachments,
      });
      onClose();
    } finally {
      setSubmitting(false);
    }
  };

  const showDayOfMonth =
    recType === "monthly" ||
    recType === "quarterly" ||
    recType === "semiannual" ||
    recType === "yearly";

  return createPortal(
    <div
      className="no-print fixed inset-0 z-[110] flex justify-end bg-slate-900/40 backdrop-blur-[1px]"
      role="dialog"
      aria-modal="true"
      aria-label={editingRule ? "Sửa đầu mục báo cáo" : "Tạo đầu mục báo cáo mới"}
      onClick={onClose}
    >
      <div
        className="vn-modal-panel w-full max-w-2xl h-full bg-white border-l border-workspace-border shadow-2xl flex flex-col"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Header */}
        <div className="shrink-0 px-6 py-4 border-b border-workspace-border flex items-start justify-between gap-3">
          <div>
            <h2 className="text-base font-semibold text-workspace-ink">
              {editingRule ? "Chỉnh sửa đầu mục báo cáo" : "Tạo lịch báo cáo mới"}
            </h2>
            <p className="text-xs text-workspace-muted mt-0.5">
              {editingRule
                ? "Thay đổi quy tắc sẽ không ảnh hưởng đến các kỳ đã đánh dấu hoàn thành."
                : "Thiết lập thông tin chung, tệp đính kèm, chu kỳ lặp và mốc nhắc trước hạn."}
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Đóng biểu mẫu"
            className="p-1.5 rounded-lg text-workspace-muted hover:text-workspace-ink hover:bg-slate-100"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Body */}
        <div className="flex-1 overflow-y-auto px-6 py-5 flex flex-col gap-6">
          {/* Group 1: General Info */}
          <section className="flex flex-col gap-3.5">
            <div className="flex items-center gap-2 text-xs font-semibold uppercase tracking-wider text-workspace-primary">
              <FileText className="w-3.5 h-3.5" />
              1. Thông tin chung
            </div>

            <div className="flex flex-col gap-1">
              <label className="text-xs font-medium text-workspace-ink">
                Tên đầu mục báo cáo <span className="text-status-danger">*</span>
              </label>
              <input
                type="text"
                value={title}
                onChange={(e) => {
                  setTitle(e.target.value);
                  setErrors((prev) => ({ ...prev, title: undefined }));
                }}
                placeholder="Ví dụ: Báo cáo công tác tháng..."
                className="h-9 px-3 rounded-lg border border-workspace-border text-sm focus:outline-none focus:ring-2 focus:ring-workspace-primary/30"
              />
              {errors.title && (
                <p className="text-[11px] text-status-danger">{errors.title}</p>
              )}
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
              <div className="flex flex-col gap-1">
                <div className="flex items-center justify-between">
                  <label className="text-xs font-medium text-workspace-ink">
                    Loại báo cáo <span className="text-status-danger">*</span>
                  </label>
                  <button
                    type="button"
                    onClick={() => setShowNewCat((v) => !v)}
                    className="text-[11px] font-semibold text-workspace-primary hover:underline inline-flex items-center gap-0.5"
                  >
                    <Plus className="w-3 h-3" />
                    Tạo nhanh loại
                  </button>
                </div>
                <select
                  value={categoryId}
                  onChange={(e) => {
                    setCategoryId(e.target.value);
                    setErrors((prev) => ({ ...prev, categoryId: undefined }));
                  }}
                  className="h-9 px-2.5 rounded-lg border border-workspace-border text-sm bg-white focus:outline-none focus:ring-2 focus:ring-workspace-primary/30"
                >
                  <option value="">-- Chọn loại --</option>
                  {categories.map((cat) => (
                    <option key={cat.id} value={cat.id}>
                      {cat.name}
                    </option>
                  ))}
                </select>
                {errors.categoryId && (
                  <p className="text-[11px] text-status-danger">{errors.categoryId}</p>
                )}
              </div>

              <div className="flex flex-col gap-1">
                <label className="text-xs font-medium text-workspace-ink">
                  Mức ưu tiên
                </label>
                <select
                  value={priority}
                  onChange={(e) => setPriority(e.target.value as ReportPriority)}
                  className="h-9 px-2.5 rounded-lg border border-workspace-border text-sm bg-white focus:outline-none focus:ring-2 focus:ring-workspace-primary/30"
                >
                  <option value="low">Thấp</option>
                  <option value="normal">Bình thường</option>
                  <option value="high">Cao</option>
                  <option value="urgent">Khẩn</option>
                </select>
              </div>
            </div>

            {showNewCat && (
              <div className="p-3 rounded-xl bg-slate-50 border border-workspace-border flex flex-col gap-2.5">
                <div className="flex items-center gap-2">
                  <input
                    type="text"
                    value={newCatName}
                    onChange={(e) => setNewCatName(e.target.value)}
                    placeholder="Tên loại mới (VD: Hành chính, Tài chính...)"
                    className="flex-1 h-8 px-2.5 rounded-lg border border-workspace-border text-xs bg-white focus:outline-none focus:ring-2 focus:ring-workspace-primary/30"
                  />
                  <Button
                    variant="primary"
                    size="sm"
                    onClick={() => void handleQuickCreateCategory()}
                  >
                    Thêm
                  </Button>
                </div>
                <div className="flex items-center gap-2 flex-wrap">
                  <span className="text-[11px] text-workspace-muted">Màu nhận diện:</span>
                  {CATEGORY_COLOR_PRESETS.map((hex) => (
                    <button
                      key={hex}
                      type="button"
                      onClick={() => setNewCatColor(hex)}
                      aria-label={`Chọn màu ${hex}`}
                      className={`w-5 h-5 rounded-full transition-transform ${
                        newCatColor === hex ? "scale-110 ring-2 ring-offset-1 ring-workspace-primary" : ""
                      }`}
                      style={{ backgroundColor: hex }}
                    />
                  ))}
                </div>
              </div>
            )}

            <div className="flex flex-col gap-1">
              <label className="text-xs font-medium text-workspace-ink">
                Đơn vị nhận
              </label>
              <input
                type="text"
                value={recipient}
                onChange={(e) => setRecipient(e.target.value)}
                placeholder="Ví dụ: Văn phòng, Phòng Kế hoạch..."
                className="h-9 px-3 rounded-lg border border-workspace-border text-sm focus:outline-none focus:ring-2 focus:ring-workspace-primary/30"
              />
            </div>

            <div className="flex flex-col gap-1">
              <label className="text-xs font-medium text-workspace-ink">
                Ghi chú
              </label>
              <textarea
                rows={2}
                value={notes}
                onChange={(e) => setNotes(e.target.value)}
                placeholder="Lưu ý về số liệu cần tổng hợp hoặc cách nộp..."
                className="px-3 py-2 rounded-lg border border-workspace-border text-sm resize-none focus:outline-none focus:ring-2 focus:ring-workspace-primary/30"
              />
            </div>
          </section>

          <hr className="border-workspace-border" />

          {/* Group 2: Attachments (3 roles) */}
          <section className="flex flex-col gap-3.5">
            <div className="flex items-center gap-2 text-xs font-semibold uppercase tracking-wider text-workspace-primary">
              <Paperclip className="w-3.5 h-3.5" />
              2. Tệp đính kèm (3 vai trò)
            </div>

            <div className="p-3.5 rounded-xl bg-slate-50 border border-workspace-border flex flex-col gap-3">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div className="flex flex-col gap-1">
                  <label className="text-[11px] font-medium text-workspace-muted">
                    Vai trò tệp
                  </label>
                  <select
                    value={attRole}
                    onChange={(e) => setAttRole(e.target.value as ReportAttachmentRole)}
                    className="h-8 px-2.5 rounded-lg border border-workspace-border text-xs bg-white"
                  >
                    <option value="reference">Văn bản căn cứ</option>
                    <option value="template">Biểu mẫu</option>
                    <option value="output">Sản phẩm</option>
                  </select>
                </div>

                <div className="flex flex-col gap-1">
                  <label className="text-[11px] font-medium text-workspace-muted">
                    Chế độ lưu trữ
                  </label>
                  <select
                    value={attStorage}
                    onChange={(e) => setAttStorage(e.target.value as AttachmentStorageMode)}
                    className="h-8 px-2.5 rounded-lg border border-workspace-border text-xs bg-white"
                  >
                    <option value="copied">Sao chép vào ứng dụng</option>
                    <option value="linked">Chỉ liên kết đường dẫn</option>
                  </select>
                </div>
              </div>

              <div className="flex flex-wrap items-center gap-2">
                <input
                  ref={fileInputRef}
                  type="file"
                  accept=".docx,.xlsx,.xls,.ods,.pdf"
                  className="hidden"
                  onChange={handlePickLocalFile}
                />
                <Button
                  variant="secondary"
                  size="sm"
                  icon={<FolderOpen className="w-3.5 h-3.5" />}
                  onClick={() => fileInputRef.current?.click()}
                >
                  Chọn từ máy
                </Button>

                {templates.length > 0 && (
                  <div className="flex items-center gap-1.5 flex-1 min-w-[200px]">
                    <select
                      value={selectedTemplateId}
                      onChange={(e) => setSelectedTemplateId(e.target.value)}
                      className="flex-1 h-8 px-2 rounded-lg border border-workspace-border text-xs bg-white"
                    >
                      <option value="">Chọn từ Kho mẫu của tôi...</option>
                      {templates.map((tpl) => (
                        <option key={tpl.id} value={tpl.id}>
                          {tpl.title}
                        </option>
                      ))}
                    </select>
                    <Button
                      variant="secondary"
                      size="sm"
                      disabled={!selectedTemplateId}
                      icon={<LayoutTemplate className="w-3.5 h-3.5" />}
                      onClick={handleAddFromTemplate}
                    >
                      Gắn
                    </Button>
                  </div>
                )}
              </div>
            </div>

            {attachments.length > 0 ? (
              <div className="flex flex-col gap-1.5">
                {attachments.map((att) => (
                  <div
                    key={att.id}
                    className="flex items-center justify-between gap-2 px-3 py-2 rounded-lg border border-workspace-border bg-white text-xs"
                  >
                    <div className="min-w-0 flex items-center gap-2">
                      <span className="shrink-0 px-2 py-0.5 rounded bg-blue-50 text-blue-700 border border-blue-200 text-[10px] font-semibold">
                        {ROLE_LABELS[att.role]}
                      </span>
                      <span className="truncate font-medium text-workspace-ink">
                        {att.name}
                      </span>
                      <span className="shrink-0 text-[11px] text-workspace-muted">
                        ({att.storage_mode === "copied" ? "Sao chép" : "Liên kết"})
                      </span>
                    </div>
                    <button
                      type="button"
                      onClick={() =>
                        setAttachments((prev) => prev.filter((item) => item.id !== att.id))
                      }
                      aria-label={`Gỡ tệp ${att.name}`}
                      className="p-1 rounded text-workspace-muted hover:text-status-danger hover:bg-red-50"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                    </button>
                  </div>
                ))}
              </div>
            ) : (
              <p className="text-xs text-workspace-muted">
                Chưa có tệp nào. Bạn có thể gắn văn bản căn cứ, biểu mẫu hoặc sản phẩm báo cáo.
              </p>
            )}
          </section>

          <hr className="border-workspace-border" />

          {/* Group 3: Recurrence */}
          <section className="flex flex-col gap-3.5">
            <div className="flex items-center gap-2 text-xs font-semibold uppercase tracking-wider text-workspace-primary">
              <CalendarRange className="w-3.5 h-3.5" />
              3. Chu kỳ lặp &amp; ngày hạn
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
              <div className="flex flex-col gap-1">
                <label className="text-xs font-medium text-workspace-ink">
                  Chu kỳ
                </label>
                <select
                  value={recType}
                  onChange={(e) => setRecType(e.target.value as ReportRecurrenceType)}
                  className="h-9 px-2.5 rounded-lg border border-workspace-border text-sm bg-white"
                >
                  {(Object.keys(RECURRENCE_LABELS) as ReportRecurrenceType[]).map((key) => (
                    <option key={key} value={key}>
                      {RECURRENCE_LABELS[key]}
                    </option>
                  ))}
                </select>
              </div>

              <div className="flex flex-col gap-1">
                <label className="text-xs font-medium text-workspace-ink">
                  Né cuối tuần
                </label>
                <select
                  value={weekendShift}
                  onChange={(e) => setWeekendShift(e.target.value as WeekendShiftPolicy)}
                  className="h-9 px-2.5 rounded-lg border border-workspace-border text-sm bg-white"
                >
                  {(Object.keys(WEEKEND_SHIFT_LABELS) as WeekendShiftPolicy[]).map((key) => (
                    <option key={key} value={key}>
                      {WEEKEND_SHIFT_LABELS[key]}
                    </option>
                  ))}
                </select>
              </div>
            </div>

            {showDayOfMonth && (
              <div className="flex flex-wrap items-center gap-4">
                <label className="inline-flex items-center gap-2 text-xs font-medium text-workspace-ink cursor-pointer">
                  <input
                    type="checkbox"
                    checked={useLastDayOfMonth}
                    onChange={(e) => {
                      setUseLastDayOfMonth(e.target.checked);
                      setErrors((prev) => ({ ...prev, dueDayOfMonth: undefined }));
                    }}
                    className="rounded border-slate-300"
                  />
                  Hạn vào ngày cuối tháng
                </label>

                {!useLastDayOfMonth && (
                  <div className="flex items-center gap-2">
                    <span className="text-xs text-workspace-muted">Ngày hạn trong tháng:</span>
                    <input
                      type="number"
                      min={1}
                      max={31}
                      value={dueDayOfMonth}
                      onChange={(e) => {
                        setDueDayOfMonth(e.target.value);
                        setErrors((prev) => ({ ...prev, dueDayOfMonth: undefined }));
                      }}
                      className="w-20 h-8 px-2.5 rounded-lg border border-workspace-border text-xs tabular-nums"
                    />
                  </div>
                )}
                {errors.dueDayOfMonth && (
                  <p className="text-[11px] text-status-danger w-full">{errors.dueDayOfMonth}</p>
                )}
              </div>
            )}

            {(recType === "weekly" || recType === "biweekly") && (
              <div className="flex items-center gap-2">
                <label className="text-xs font-medium text-workspace-ink">
                  Ngày hạn trong tuần:
                </label>
                <select
                  value={dayOfWeek}
                  onChange={(e) => setDayOfWeek(e.target.value)}
                  className="h-8 px-2.5 rounded-lg border border-workspace-border text-xs bg-white"
                >
                  {WEEKDAY_NAMES_VI.map((label, idx) => (
                    <option key={label} value={idx}>
                      {label}
                    </option>
                  ))}
                </select>
              </div>
            )}

            {recType === "custom" && (
              <div className="flex flex-col gap-1">
                <div className="flex items-center gap-2">
                  <label className="text-xs font-medium text-workspace-ink">
                    Lặp lại mỗi:
                  </label>
                  <input
                    type="number"
                    min={1}
                    max={730}
                    value={customIntervalDays}
                    onChange={(e) => {
                      setCustomIntervalDays(e.target.value);
                      setErrors((prev) => ({ ...prev, customIntervalDays: undefined }));
                    }}
                    className="w-24 h-8 px-2.5 rounded-lg border border-workspace-border text-xs tabular-nums"
                  />
                  <span className="text-xs text-workspace-muted">ngày</span>
                </div>
                {errors.customIntervalDays && (
                  <p className="text-[11px] text-status-danger">{errors.customIntervalDays}</p>
                )}
              </div>
            )}

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5">
              <div className="flex flex-col gap-1">
                <label className="text-xs font-medium text-workspace-ink">
                  Ngày bắt đầu <span className="text-status-danger">*</span>
                </label>
                <input
                  type="date"
                  value={startDate}
                  onChange={(e) => {
                    setStartDate(e.target.value);
                    setErrors((prev) => ({ ...prev, startDate: undefined, endDate: undefined }));
                  }}
                  className="h-9 px-3 rounded-lg border border-workspace-border text-sm tabular-nums"
                />
                {errors.startDate && (
                  <p className="text-[11px] text-status-danger">{errors.startDate}</p>
                )}
              </div>

              <div className="flex flex-col gap-1">
                <label className="text-xs font-medium text-workspace-ink">
                  Ngày kết thúc (tùy chọn)
                </label>
                <input
                  type="date"
                  value={endDate}
                  onChange={(e) => {
                    setEndDate(e.target.value);
                    setErrors((prev) => ({ ...prev, endDate: undefined }));
                  }}
                  className="h-9 px-3 rounded-lg border border-workspace-border text-sm tabular-nums"
                />
                {errors.endDate && (
                  <p className="text-[11px] text-status-danger">{errors.endDate}</p>
                )}
              </div>
            </div>
          </section>

          <hr className="border-workspace-border" />

          {/* Group 4: Reminders */}
          <section className="flex flex-col gap-3.5">
            <div className="flex items-center gap-2 text-xs font-semibold uppercase tracking-wider text-workspace-primary">
              <Bell className="w-3.5 h-3.5" />
              4. Mốc nhắc nhở trước hạn
            </div>

            <div className="flex flex-wrap gap-2">
              {PRESET_REMIND_DAYS.map((day) => {
                const active = remindDays.includes(day);
                return (
                  <button
                    key={day}
                    type="button"
                    onClick={() => toggleRemindDay(day)}
                    aria-pressed={active}
                    className={`h-8 px-3 rounded-lg text-xs font-medium border transition-colors ${
                      active
                        ? "bg-workspace-primary text-white border-workspace-primary"
                        : "bg-white text-workspace-muted border-workspace-border hover:text-workspace-ink hover:bg-slate-50"
                    }`}
                  >
                    {day === 0 ? "Đúng hạn" : `Trước ${day} ngày`}
                  </button>
                );
              })}
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3.5 items-end">
              <div className="flex flex-col gap-1">
                <label className="text-xs font-medium text-workspace-ink">
                  Thêm mốc ngày tùy chỉnh
                </label>
                <div className="flex items-center gap-2">
                  <input
                    type="number"
                    min={0}
                    max={365}
                    value={customRemindDay}
                    onChange={(e) => setCustomRemindDay(e.target.value)}
                    placeholder="VD: 10"
                    className="flex-1 h-9 px-3 rounded-lg border border-workspace-border text-sm tabular-nums"
                  />
                  <Button variant="secondary" size="sm" onClick={handleAddCustomRemindDay}>
                    Thêm
                  </Button>
                </div>
                {errors.remindDays && (
                  <p className="text-[11px] text-status-danger">{errors.remindDays}</p>
                )}
              </div>

              <div className="flex flex-col gap-1">
                <label className="text-xs font-medium text-workspace-ink">
                  Giờ nhắc trong ngày
                </label>
                <input
                  type="time"
                  value={remindTime}
                  onChange={(e) => setRemindTime(e.target.value)}
                  className="h-9 px-3 rounded-lg border border-workspace-border text-sm tabular-nums"
                />
              </div>
            </div>

            {remindDays.length > 0 && (
              <div className="text-xs text-workspace-muted">
                Mốc đang bật:{" "}
                <strong className="text-workspace-ink">
                  {remindDays.map((d) => (d === 0 ? "đúng hạn" : `${d} ngày`)).join(", ")}
                </strong>{" "}
                lúc <strong className="text-workspace-ink tabular-nums">{remindTime}</strong>.
              </div>
            )}
          </section>
        </div>

        {/* Footer */}
        <div className="shrink-0 px-6 py-3.5 bg-slate-50 border-t border-workspace-border flex items-center justify-end gap-2">
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            disabled={submitting}
            onClick={() => void handleSubmit()}
          >
            {submitting
              ? "Đang lưu..."
              : editingRule
                ? "Lưu thay đổi"
                : "Tạo đầu mục"}
          </Button>
        </div>
      </div>
    </div>,
    document.body
  );
}
