import { useEffect, useMemo, useRef, useState, type ReactNode } from "react";
import { createPortal } from "react-dom";
import {
  CalendarClock,
  Clock,
  CornerDownLeft,
  FileSearch,
  FileText,
  FolderOpen,
  LayoutTemplate,
  Moon,
  PanelLeft,
  Palette,
  Search,
  Settings,
  Sun,
  Table2,
} from "lucide-react";
import { useAppStore } from "@/store/useAppStore";

interface CommandItem {
  id: string;
  group: "Hành động nhanh" | "Tài liệu mở gần đây" | "Mẫu của tôi";
  title: string;
  subtitle?: string;
  shortcut?: string;
  icon: ReactNode;
  keywords: string;
  run: () => void;
}

function normalizeVi(text: string): string {
  return text
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/đ/g, "d")
    .trim();
}

interface CommandPaletteProps {
  open: boolean;
  onClose: () => void;
}

export function CommandPalette({ open, onClose }: CommandPaletteProps) {
  const openFromDisk = useAppStore((s) => s.openFromDisk);
  const createNewDocument = useAppStore((s) => s.createNewDocument);
  const setActiveView = useAppStore((s) => s.setActiveView);
  const toggleSidebar = useAppStore((s) => s.toggleSidebar);
  const sidebarCollapsed = useAppStore((s) => s.sidebarCollapsed);
  const theme = useAppStore((s) => s.theme);
  const toggleTheme = useAppStore((s) => s.toggleTheme);
  const visualTheme = useAppStore((s) => s.visualTheme);
  const setVisualTheme = useAppStore((s) => s.setVisualTheme);
  const recentFiles = useAppStore((s) => s.recentFiles);
  const openRecentFile = useAppStore((s) => s.openRecentFile);
  const templates = useAppStore((s) => s.templates);

  const [query, setQuery] = useState("");
  const [activeIndex, setActiveIndex] = useState(0);
  const inputRef = useRef<HTMLInputElement | null>(null);
  const listRef = useRef<HTMLDivElement | null>(null);

  const items = useMemo<CommandItem[]>(() => {
    const actions: CommandItem[] = [
      {
        id: "action-open",
        group: "Hành động nhanh",
        title: "Mở tệp từ máy tính",
        subtitle: "Hỗ trợ .docx, .xlsx, .xls, .ods, .pdf",
        shortcut: "Ctrl+O",
        icon: <FolderOpen className="w-4 h-4 text-workspace-primary" />,
        keywords: "mo tep file open disk",
        run: () => void openFromDisk(),
      },
      {
        id: "action-new-docx",
        group: "Hành động nhanh",
        title: "Tạo văn bản mới (.docx)",
        icon: <FileText className="w-4 h-4 text-blue-600" />,
        keywords: "tao van ban moi word docx soan thao",
        run: () => createNewDocument("docx"),
      },
      {
        id: "action-new-xlsx",
        group: "Hành động nhanh",
        title: "Tạo bảng tính mới (.xlsx)",
        icon: <Table2 className="w-4 h-4 text-emerald-600" />,
        keywords: "tao bang tinh moi excel xlsx",
        run: () => createNewDocument("xlsx"),
      },
      {
        id: "action-new-pdf",
        group: "Hành động nhanh",
        title: "Mở không gian PDF (.pdf)",
        icon: <FileSearch className="w-4 h-4 text-rose-600" />,
        keywords: "mo khong gian pdf tai lieu",
        run: () => createNewDocument("pdf"),
      },
      {
        id: "action-toggle-theme",
        group: "Hành động nhanh",
        title:
          theme === "dark"
            ? "Chuyển sang giao diện Sáng"
            : "Chuyển sang giao diện Tối",
        icon:
          theme === "dark" ? (
            <Sun className="w-4 h-4 text-amber-400" />
          ) : (
            <Moon className="w-4 h-4 text-slate-500" />
          ),
        keywords: "dark light sang toi giao dien theme",
        run: toggleTheme,
      },
      {
        id: "action-toggle-visual",
        group: "Hành động nhanh",
        title:
          visualTheme === "vn"
            ? "Đổi chủ đề sang Mặc định"
            : "Đổi chủ đề sang Việt Nam",
        subtitle:
          visualTheme === "vn"
            ? "Ẩn họa tiết trang trí và lịch Âm"
            : "Hiện Trống đồng, dây điện phố Việt và lịch Âm",
        icon: <Palette className="w-4 h-4 text-amber-500" />,
        keywords: "chu de viet nam mac dinh trong dong hoa tiet am lich",
        run: () => setVisualTheme(visualTheme === "vn" ? "default" : "vn"),
      },
      {
        id: "action-toggle-sidebar",
        group: "Hành động nhanh",
        title: sidebarCollapsed ? "Mở rộng thanh bên" : "Thu gọn thanh bên",
        shortcut: "Ctrl+B",
        icon: <PanelLeft className="w-4 h-4 text-workspace-muted" />,
        keywords: "thu gon mo rong thanh ben sidebar dock",
        run: toggleSidebar,
      },
      {
        id: "action-reports",
        group: "Hành động nhanh",
        title: "Mở Lịch & Báo cáo",
        subtitle: "Theo dõi kỳ báo cáo định kỳ và hạn nộp",
        icon: <CalendarClock className="w-4 h-4 text-amber-600" />,
        keywords: "lich bao cao dinh ky han nop nhac viec reports",
        run: () => setActiveView("reports"),
      },
      {
        id: "action-templates",
        group: "Hành động nhanh",
        title: "Mở Kho mẫu của tôi",
        icon: <LayoutTemplate className="w-4 h-4 text-workspace-muted" />,
        keywords: "kho mau template bao cao",
        run: () => setActiveView("templates"),
      },
      {
        id: "action-settings",
        group: "Hành động nhanh",
        title: "Mở Cài đặt hệ thống",
        icon: <Settings className="w-4 h-4 text-workspace-muted" />,
        keywords: "cai dat settings cau hinh",
        run: () => setActiveView("settings"),
      },
    ];

    const recentItems: CommandItem[] = recentFiles.slice(0, 8).map((file) => ({
      id: `recent-${file.path}`,
      group: "Tài liệu mở gần đây",
      title: file.name,
      subtitle: file.path,
      icon: <Clock className="w-4 h-4 text-workspace-muted" />,
      keywords: `${file.name} ${file.path} ${file.fileType}`,
      run: () => void openRecentFile(file),
    }));

    const templateItems: CommandItem[] = templates.slice(0, 6).map((tpl) => ({
      id: `tpl-${tpl.id}`,
      group: "Mẫu của tôi",
      title: tpl.title,
      subtitle: tpl.category,
      icon: <LayoutTemplate className="w-4 h-4 text-blue-600" />,
      keywords: `${tpl.title} ${tpl.category} ${tpl.description}`,
      run: () => createNewDocument(tpl.moduleType, tpl),
    }));

    return [...actions, ...recentItems, ...templateItems];
  }, [
    createNewDocument,
    openFromDisk,
    openRecentFile,
    recentFiles,
    setActiveView,
    setVisualTheme,
    sidebarCollapsed,
    templates,
    theme,
    toggleSidebar,
    toggleTheme,
    visualTheme,
  ]);

  const filtered = useMemo(() => {
    const q = normalizeVi(query);
    if (!q) return items;
    return items.filter((item) => {
      const hay = normalizeVi(
        `${item.title} ${item.subtitle ?? ""} ${item.group} ${item.keywords}`
      );
      return hay.includes(q);
    });
  }, [items, query]);

  const grouped = useMemo(() => {
    const groups: { label: CommandItem["group"]; entries: { item: CommandItem; index: number }[] }[] = [];
    const order: CommandItem["group"][] = [
      "Hành động nhanh",
      "Tài liệu mở gần đây",
      "Mẫu của tôi",
    ];
    for (const label of order) {
      const entries: { item: CommandItem; index: number }[] = [];
      filtered.forEach((item, index) => {
        if (item.group === label) entries.push({ item, index });
      });
      if (entries.length > 0) groups.push({ label, entries });
    }
    return groups;
  }, [filtered]);

  useEffect(() => {
    if (!open) return;
    setQuery("");
    setActiveIndex(0);
    const id = window.requestAnimationFrame(() => inputRef.current?.focus());
    return () => window.cancelAnimationFrame(id);
  }, [open]);

  useEffect(() => {
    setActiveIndex(0);
  }, [query]);

  useEffect(() => {
    if (!open) return;
    const node = listRef.current?.querySelector<HTMLButtonElement>(
      `[data-cmd-idx="${activeIndex}"]`
    );
    node?.scrollIntoView({ block: "nearest" });
  }, [activeIndex, open]);

  if (!open) return null;

  const execute = (item?: CommandItem) => {
    if (!item) return;
    onClose();
    item.run();
  };

  return createPortal(
    <div
      className="no-print fixed inset-0 z-[120] flex items-start justify-center pt-[12vh] px-4 bg-slate-900/40 backdrop-blur-[1.5px]"
      role="dialog"
      aria-modal="true"
      aria-label="Tìm nhanh lệnh và tài liệu"
      onClick={onClose}
    >
      <div
        className="vn-modal-panel w-full max-w-xl rounded-2xl bg-white border border-workspace-border shadow-2xl overflow-hidden flex flex-col max-h-[68vh]"
        onClick={(e) => e.stopPropagation()}
        onKeyDown={(e) => {
          if (e.key === "Escape") {
            e.preventDefault();
            onClose();
          } else if (e.key === "ArrowDown") {
            e.preventDefault();
            setActiveIndex((idx) =>
              filtered.length === 0 ? 0 : (idx + 1) % filtered.length
            );
          } else if (e.key === "ArrowUp") {
            e.preventDefault();
            setActiveIndex((idx) =>
              filtered.length === 0
                ? 0
                : (idx - 1 + filtered.length) % filtered.length
            );
          } else if (e.key === "Enter") {
            e.preventDefault();
            execute(filtered[activeIndex]);
          }
        }}
      >
        {/* Search Input */}
        <div className="flex items-center gap-3 px-4 py-3.5 border-b border-workspace-border">
          <Search className="w-4 h-4 text-workspace-muted shrink-0" />
          <input
            ref={inputRef}
            type="text"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
            placeholder="Tìm hành động, tài liệu gần đây, mẫu báo cáo..."
            className="flex-1 bg-transparent border-none outline-none text-sm text-workspace-ink placeholder:text-slate-400"
          />
          <kbd className="text-[10px] font-semibold px-1.5 py-0.5 rounded bg-slate-100 border border-workspace-border text-workspace-muted">
            Esc
          </kbd>
        </div>

        {/* Results */}
        <div ref={listRef} className="overflow-y-auto p-2 flex-1 min-h-0">
          {grouped.length === 0 ? (
            <div className="py-10 text-center text-xs text-workspace-muted">
              Không tìm thấy lệnh hoặc tài liệu phù hợp với &ldquo;{query}&rdquo;.
            </div>
          ) : (
            grouped.map((group) => (
              <div key={group.label} className="mb-2 last:mb-0">
                <div className="px-2.5 py-1.5 text-[10px] font-semibold uppercase tracking-wider text-slate-400">
                  {group.label}
                </div>
                <div className="flex flex-col gap-0.5">
                  {group.entries.map(({ item, index }) => {
                    const isActive = index === activeIndex;
                    return (
                      <button
                        key={item.id}
                        data-cmd-idx={index}
                        type="button"
                        onMouseEnter={() => setActiveIndex(index)}
                        onClick={() => execute(item)}
                        className={`w-full flex items-center gap-3 px-3 py-2 rounded-lg text-left transition-colors ${
                          isActive
                            ? "bg-blue-50 text-workspace-primary"
                            : "text-workspace-ink hover:bg-slate-50"
                        }`}
                      >
                        <span className="shrink-0 flex items-center justify-center w-7 h-7 rounded-md bg-slate-100 border border-workspace-border">
                          {item.icon}
                        </span>
                        <div className="min-w-0 flex-1">
                          <div className="text-xs font-medium truncate text-workspace-ink">
                            {item.title}
                          </div>
                          {item.subtitle && (
                            <div className="text-[11px] truncate text-workspace-muted">
                              {item.subtitle}
                            </div>
                          )}
                        </div>
                        {item.shortcut ? (
                          <kbd className="shrink-0 text-[10px] font-medium px-1.5 py-0.5 rounded bg-slate-100 border border-workspace-border text-workspace-muted">
                            {item.shortcut}
                          </kbd>
                        ) : isActive ? (
                          <CornerDownLeft className="w-3.5 h-3.5 shrink-0 text-workspace-primary" />
                        ) : null}
                      </button>
                    );
                  })}
                </div>
              </div>
            ))
          )}
        </div>

        {/* Footer hint */}
        <div className="px-4 py-2 border-t border-workspace-border bg-slate-50 flex items-center justify-between text-[11px] text-workspace-muted">
          <span>Gõ không dấu để tìm nhanh hơn</span>
          <span>↑↓ di chuyển · Enter mở</span>
        </div>
      </div>
    </div>,
    document.body
  );
}
