import { useMemo, useRef, useState, type ChangeEvent } from "react";
import { FilePlus2, LayoutTemplate, Pencil, Search, Trash2, Upload } from "lucide-react";
import { Badge, ModuleBadge } from "@/components/ui/Badge";
import { Button } from "@/components/ui/Button";
import { EmptyState } from "@/components/ui/EmptyState";
import { Modal } from "@/components/ui/Modal";
import { useAppStore } from "@/store/useAppStore";
import type { DocumentTemplate } from "@/types";

const DEFAULT_CATEGORIES = ["Báo cáo", "Kế hoạch", "Biên bản", "Nội bộ", "Khác"];

export function TemplateGallery() {
  const templates = useAppStore((s) => s.templates);
  const createNewDocument = useAppStore((s) => s.createNewDocument);
  const saveUserTemplate = useAppStore((s) => s.saveUserTemplate);
  const renameUserTemplate = useAppStore((s) => s.renameUserTemplate);
  const deleteUserTemplate = useAppStore((s) => s.deleteUserTemplate);
  const addToast = useAppStore((s) => s.addToast);

  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [query, setQuery] = useState("");
  const [selectedCategory, setSelectedCategory] = useState<string>("Tất cả");

  // Import .docx modal state
  const [pendingImport, setPendingImport] = useState<{
    name: string;
    category: string;
    description: string;
    htmlContent: string;
  } | null>(null);

  // Rename/Edit modal state
  const [editingTpl, setEditingTpl] = useState<{
    id: string;
    name: string;
    category: string;
    description: string;
  } | null>(null);

  const categories = useMemo(() => {
    const unique = Array.from(new Set(templates.map((t) => t.category)));
    return ["Tất cả", ...unique];
  }, [templates]);

  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    return templates.filter((tpl) => {
      if (selectedCategory !== "Tất cả" && tpl.category !== selectedCategory) {
        return false;
      }
      if (!q) return true;
      return (
        tpl.title.toLowerCase().includes(q) ||
        tpl.description.toLowerCase().includes(q) ||
        tpl.category.toLowerCase().includes(q)
      );
    });
  }, [templates, selectedCategory, query]);

  const handleImportDocx = async (e: ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = "";
    if (!file) return;
    try {
      const buf = new Uint8Array(await file.arrayBuffer());
      // Dynamic import keeps heavy DOCX engine strictly out of the main bundle
      const { importDocxBytesToHtml } = await import("@/modules/docx/docxService");
      const imported = await importDocxBytesToHtml(buf);
      const baseName = file.name.replace(/\.docx$/i, "").trim() || "Mẫu mới";
      setPendingImport({
        name: baseName,
        category: "Báo cáo",
        description: "",
        htmlContent: imported.html,
      });
    } catch {
      addToast("danger", "Không thể đọc tệp .docx", "Hãy kiểm tra tệp đúng định dạng Word (.docx).");
    }
  };

  const confirmImport = () => {
    if (!pendingImport || !pendingImport.name.trim()) return;
    saveUserTemplate({
      name: pendingImport.name.trim(),
      category: pendingImport.category.trim() || "Báo cáo",
      description: pendingImport.description.trim(),
      moduleType: "docx",
      htmlContent: pendingImport.htmlContent,
    });
    setPendingImport(null);
  };

  const confirmEdit = () => {
    if (!editingTpl || !editingTpl.name.trim()) return;
    renameUserTemplate(
      editingTpl.id,
      editingTpl.name.trim(),
      editingTpl.category.trim() || "Báo cáo",
      editingTpl.description.trim()
    );
    setEditingTpl(null);
  };

  const startRename = (tpl: DocumentTemplate) => {
    setEditingTpl({
      id: tpl.id,
      name: tpl.title,
      category: tpl.category,
      description: tpl.description,
    });
  };

  return (
    <div className="w-full px-6 xl:px-8 py-6 flex flex-col gap-5">
      <input
        ref={fileInputRef}
        type="file"
        accept=".docx"
        className="hidden"
        onChange={(e) => void handleImportDocx(e)}
      />

      {/* Header bar */}
      <div className="flex flex-wrap items-center justify-between gap-3">
        <div className="flex flex-wrap items-center gap-1.5">
          {categories.map((cat) => (
            <button
              key={cat}
              type="button"
              onClick={() => setSelectedCategory(cat)}
              className={`h-8 px-3 rounded-lg text-xs font-medium border transition-colors ${
                selectedCategory === cat
                  ? "bg-workspace-primary text-white border-workspace-primary"
                  : "bg-white text-workspace-muted border-workspace-border hover:text-workspace-ink hover:bg-slate-50"
              }`}
            >
              {cat}
            </button>
          ))}
        </div>

        <div className="flex items-center gap-2">
          <div className="relative">
            <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder="Tìm mẫu của tôi..."
              className="h-8 w-52 pl-8 pr-3 rounded-lg bg-white border border-workspace-border text-xs text-workspace-ink placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-workspace-primary/25 focus:border-workspace-primary"
            />
          </div>
          <Button
            variant="primary"
            size="sm"
            icon={<Upload className="w-3.5 h-3.5" />}
            onClick={() => fileInputRef.current?.click()}
          >
            Nhập .docx làm mẫu
          </Button>
        </div>
      </div>

      {filtered.length === 0 ? (
        <EmptyState
          icon={<LayoutTemplate className="w-6 h-6 text-blue-600" />}
          title={
            templates.length === 0
              ? "Kho mẫu của bạn đang trống"
              : "Không tìm thấy mẫu phù hợp"
          }
          description={
            templates.length === 0
              ? "Nhập một tệp .docx (ví dụ: Báo cáo tuần, Kế hoạch tháng...) và đặt tên riêng để tái sử dụng nhanh bất cứ lúc nào. Hoặc mở tài liệu đang soạn và bấm 'Lưu làm mẫu'."
              : "Thử từ khóa khác hoặc chọn danh mục 'Tất cả'."
          }
          action={
            <>
              <Button
                variant="primary"
                size="sm"
                icon={<Upload className="w-3.5 h-3.5" />}
                onClick={() => fileInputRef.current?.click()}
              >
                Nhập tệp .docx làm mẫu
              </Button>
              <Button
                variant="secondary"
                size="sm"
                icon={<FilePlus2 className="w-3.5 h-3.5" />}
                onClick={() => createNewDocument("docx")}
              >
                Tạo văn bản mới
              </Button>
            </>
          }
        />
      ) : (
        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4 pb-6">
          {filtered.map((tpl) => (
            <div
              key={tpl.id}
              className="bg-white border border-workspace-border rounded-xl p-5 shadow-card flex flex-col gap-3 hover:border-blue-300 transition-colors"
            >
              <div className="flex items-center justify-between gap-2">
                <Badge variant="primary">{tpl.category}</Badge>
                <ModuleBadge type={tpl.moduleType} />
              </div>

              <div>
                <h3 className="text-[15px] font-semibold text-workspace-ink">
                  {tpl.title}
                </h3>
                {tpl.description && (
                  <p className="mt-1 text-xs text-workspace-muted leading-relaxed">
                    {tpl.description}
                  </p>
                )}
              </div>

              <div className="rounded-lg bg-slate-50 border border-slate-200/80 p-3 text-[11px] font-medium text-slate-600 whitespace-pre-line leading-relaxed min-h-[76px] line-clamp-4">
                {tpl.previewSnippet}
              </div>

              <div className="mt-auto pt-1 flex items-center gap-2">
                <Button
                  variant="primary"
                  size="sm"
                  className="flex-1"
                  onClick={() => createNewDocument(tpl.moduleType, tpl)}
                >
                  Dùng mẫu
                </Button>
                <button
                  type="button"
                  onClick={() => startRename(tpl)}
                  className="h-8 w-8 inline-flex items-center justify-center rounded-lg border border-workspace-border bg-white text-slate-600 hover:bg-slate-50 hover:text-workspace-ink"
                  title="Đổi tên / sửa thông tin mẫu"
                  aria-label="Đổi tên mẫu"
                >
                  <Pencil className="w-3.5 h-3.5" />
                </button>
                <button
                  type="button"
                  onClick={() => deleteUserTemplate(tpl.id)}
                  className="h-8 w-8 inline-flex items-center justify-center rounded-lg border border-red-200 bg-white text-red-600 hover:bg-red-50"
                  title="Xóa mẫu"
                  aria-label="Xóa mẫu"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                </button>
              </div>
            </div>
          ))}
        </div>
      )}

      {/* Import .docx as template modal */}
      <Modal
        open={pendingImport !== null}
        title="Lưu tệp thành mẫu của tôi"
        description="Đặt tên và phân loại để dễ tìm lại (ví dụ: Báo cáo tuần, Báo cáo tháng...)."
        onClose={() => setPendingImport(null)}
        footer={
          <>
            <Button variant="secondary" size="sm" onClick={() => setPendingImport(null)}>
              Hủy
            </Button>
            <Button
              variant="primary"
              size="sm"
              disabled={!pendingImport?.name.trim()}
              onClick={confirmImport}
            >
              Lưu vào kho mẫu
            </Button>
          </>
        }
      >
        {pendingImport && (
          <div className="space-y-3 text-xs">
            <label className="block">
              <span className="block mb-1 font-medium">Tên mẫu</span>
              <input
                autoFocus
                className="h-8 w-full px-2.5 rounded-lg border border-workspace-border focus:outline-none focus:ring-2 focus:ring-blue-200"
                value={pendingImport.name}
                placeholder="VD: Báo cáo tuần"
                onChange={(e) =>
                  setPendingImport({ ...pendingImport, name: e.target.value })
                }
              />
            </label>
            <label className="block">
              <span className="block mb-1 font-medium">Danh mục</span>
              <input
                list="vn-tpl-cats"
                className="h-8 w-full px-2.5 rounded-lg border border-workspace-border focus:outline-none focus:ring-2 focus:ring-blue-200"
                value={pendingImport.category}
                onChange={(e) =>
                  setPendingImport({ ...pendingImport, category: e.target.value })
                }
              />
              <datalist id="vn-tpl-cats">
                {DEFAULT_CATEGORIES.map((c) => (
                  <option key={c} value={c} />
                ))}
              </datalist>
            </label>
            <label className="block">
              <span className="block mb-1 font-medium">Mô tả ngắn (tùy chọn)</span>
              <input
                className="h-8 w-full px-2.5 rounded-lg border border-workspace-border focus:outline-none focus:ring-2 focus:ring-blue-200"
                value={pendingImport.description}
                placeholder="Ghi chú cách sử dụng mẫu này…"
                onChange={(e) =>
                  setPendingImport({ ...pendingImport, description: e.target.value })
                }
              />
            </label>
          </div>
        )}
      </Modal>

      {/* Rename / edit template modal */}
      <Modal
        open={editingTpl !== null}
        title="Sửa thông tin mẫu"
        onClose={() => setEditingTpl(null)}
        footer={
          <>
            <Button variant="secondary" size="sm" onClick={() => setEditingTpl(null)}>
              Hủy
            </Button>
            <Button
              variant="primary"
              size="sm"
              disabled={!editingTpl?.name.trim()}
              onClick={confirmEdit}
            >
              Lưu thay đổi
            </Button>
          </>
        }
      >
        {editingTpl && (
          <div className="space-y-3 text-xs">
            <label className="block">
              <span className="block mb-1 font-medium">Tên mẫu</span>
              <input
                autoFocus
                className="h-8 w-full px-2.5 rounded-lg border border-workspace-border focus:outline-none focus:ring-2 focus:ring-blue-200"
                value={editingTpl.name}
                onChange={(e) => setEditingTpl({ ...editingTpl, name: e.target.value })}
              />
            </label>
            <label className="block">
              <span className="block mb-1 font-medium">Danh mục</span>
              <input
                list="vn-tpl-cats-edit"
                className="h-8 w-full px-2.5 rounded-lg border border-workspace-border focus:outline-none focus:ring-2 focus:ring-blue-200"
                value={editingTpl.category}
                onChange={(e) => setEditingTpl({ ...editingTpl, category: e.target.value })}
              />
              <datalist id="vn-tpl-cats-edit">
                {DEFAULT_CATEGORIES.map((c) => (
                  <option key={c} value={c} />
                ))}
              </datalist>
            </label>
            <label className="block">
              <span className="block mb-1 font-medium">Mô tả</span>
              <input
                className="h-8 w-full px-2.5 rounded-lg border border-workspace-border focus:outline-none focus:ring-2 focus:ring-blue-200"
                value={editingTpl.description}
                onChange={(e) => setEditingTpl({ ...editingTpl, description: e.target.value })}
              />
            </label>
          </div>
        )}
      </Modal>
    </div>
  );
}
