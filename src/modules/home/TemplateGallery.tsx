import { useMemo, useState } from "react";
import { LayoutTemplate, Search } from "lucide-react";
import { Badge, ModuleBadge } from "@/components/ui/Badge";
import { Button } from "@/components/ui/Button";
import { EmptyState } from "@/components/ui/EmptyState";
import { useAppStore } from "@/store/useAppStore";

export function TemplateGallery() {
  const templates = useAppStore((s) => s.templates);
  const createNewDocument = useAppStore((s) => s.createNewDocument);

  const [query, setQuery] = useState("");
  const [selectedCategory, setSelectedCategory] = useState<string>("Tất cả");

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
        tpl.standardBadge.toLowerCase().includes(q)
      );
    });
  }, [templates, selectedCategory, query]);

  return (
    <div className="w-full max-w-6xl mx-auto px-6 py-6 flex flex-col gap-5">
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

        <div className="relative">
          <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-1/2 -translate-y-1/2 pointer-events-none" />
          <input
            type="text"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
            placeholder="Tìm mẫu văn bản..."
            className="h-8 w-60 pl-8 pr-3 rounded-lg bg-white border border-workspace-border text-xs text-workspace-ink placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-workspace-primary/25 focus:border-workspace-primary"
          />
        </div>
      </div>

      {filtered.length === 0 ? (
        <EmptyState
          icon={<LayoutTemplate className="w-6 h-6" />}
          title="Không tìm thấy biểu mẫu phù hợp"
          description="Thử từ khóa khác hoặc chọn danh mục 'Tất cả'."
        />
      ) : (
        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4 pb-6">
          {filtered.map((tpl) => (
            <div
              key={tpl.id}
              className="bg-white border border-workspace-border rounded-xl p-5 shadow-card flex flex-col gap-3 hover:border-blue-300 transition-colors"
            >
              <div className="flex items-center justify-between gap-2">
                <Badge variant="primary">{tpl.standardBadge}</Badge>
                <ModuleBadge type={tpl.moduleType} />
              </div>

              <div>
                <h3 className="text-[15px] font-semibold text-workspace-ink">
                  {tpl.title}
                </h3>
                <p className="mt-1 text-xs text-workspace-muted leading-relaxed">
                  {tpl.description}
                </p>
              </div>

              <div className="rounded-lg bg-slate-50 border border-slate-200/80 p-3 text-[11px] font-medium text-slate-600 whitespace-pre-line leading-relaxed min-h-[76px]">
                {tpl.previewSnippet}
              </div>

              <div className="mt-auto pt-1">
                <Button
                  variant="primary"
                  size="sm"
                  className="w-full"
                  onClick={() => createNewDocument(tpl.moduleType, tpl)}
                >
                  Sử dụng mẫu
                </Button>
              </div>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}
