import { useEffect, useState } from "react";
import { BookmarkPlus } from "lucide-react";
import { Button } from "@/components/ui/Button";
import { Modal } from "@/components/ui/Modal";

const CATEGORY_SUGGESTIONS = ["Báo cáo", "Kế hoạch", "Biên bản", "Nội bộ", "Khác"];

export function SaveTemplateModal({
  open,
  defaultName,
  onSave,
  onClose,
}: {
  open: boolean;
  defaultName: string;
  onSave: (data: { name: string; category: string; description: string }) => void;
  onClose: () => void;
}) {
  const [name, setName] = useState(defaultName);
  const [category, setCategory] = useState("Báo cáo");
  const [description, setDescription] = useState("");

  useEffect(() => {
    if (!open) return;
    setName(defaultName.replace(/\.docx$/i, "").trim());
    setCategory("Báo cáo");
    setDescription("");
  }, [open, defaultName]);

  const submit = () => {
    if (!name.trim()) return;
    onSave({
      name: name.trim(),
      category: category.trim() || "Báo cáo",
      description: description.trim(),
    });
    onClose();
  };

  return (
    <Modal
      open={open}
      title="Lưu thành mẫu của tôi"
      description="Đặt tên để lưu bố cục & nội dung hiện tại vào Kho mẫu của tôi (ví dụ: Báo cáo tuần, Báo cáo tháng...)."
      onClose={onClose}
      footer={
        <>
          <Button variant="secondary" size="sm" onClick={onClose}>
            Hủy
          </Button>
          <Button
            variant="primary"
            size="sm"
            disabled={!name.trim()}
            icon={<BookmarkPlus className="w-3.5 h-3.5" />}
            onClick={submit}
          >
            Lưu làm mẫu
          </Button>
        </>
      }
    >
      <div className="space-y-3 text-xs">
        <label className="block">
          <span className="block mb-1 font-medium">Tên mẫu</span>
          <input
            autoFocus
            className="h-8 w-full px-2.5 rounded-lg border border-workspace-border focus:outline-none focus:ring-2 focus:ring-blue-200"
            value={name}
            placeholder="VD: Báo cáo tuần"
            onChange={(e) => setName(e.target.value)}
            onKeyDown={(e) => e.key === "Enter" && submit()}
          />
        </label>
        <label className="block">
          <span className="block mb-1 font-medium">Danh mục</span>
          <input
            list="vn-save-tpl-cats"
            className="h-8 w-full px-2.5 rounded-lg border border-workspace-border focus:outline-none focus:ring-2 focus:ring-blue-200"
            value={category}
            onChange={(e) => setCategory(e.target.value)}
          />
          <datalist id="vn-save-tpl-cats">
            {CATEGORY_SUGGESTIONS.map((c) => (
              <option key={c} value={c} />
            ))}
          </datalist>
        </label>
        <label className="block">
          <span className="block mb-1 font-medium">Mô tả ngắn (tùy chọn)</span>
          <input
            className="h-8 w-full px-2.5 rounded-lg border border-workspace-border focus:outline-none focus:ring-2 focus:ring-blue-200"
            value={description}
            placeholder="Ghi chú khi nào dùng mẫu này…"
            onChange={(e) => setDescription(e.target.value)}
          />
        </label>
      </div>
    </Modal>
  );
}
