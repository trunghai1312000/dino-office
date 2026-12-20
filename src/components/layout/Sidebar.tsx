import {
  FileSearch,
  FileText,
  Home,
  LayoutTemplate,
  PanelLeftClose,
  PanelLeftOpen,
  Settings,
  Table2,
} from "lucide-react";
import { useAppStore } from "@/store/useAppStore";
import type { ModuleType, NavView } from "@/types";

interface NavItem {
  id: NavView;
  label: string;
  hint?: string;
  icon: typeof Home;
  moduleType?: ModuleType;
}

const PRIMARY_ITEMS: NavItem[] = [
  { id: "home", label: "Trang chủ", icon: Home },
];

const MODULE_ITEMS: NavItem[] = [
  {
    id: "docx",
    label: "Soạn thảo",
    hint: "DOCX",
    icon: FileText,
    moduleType: "docx",
  },
  {
    id: "xlsx",
    label: "Bảng tính",
    hint: "XLSX",
    icon: Table2,
    moduleType: "xlsx",
  },
  {
    id: "pdf",
    label: "Tài liệu PDF",
    hint: "PDF",
    icon: FileSearch,
    moduleType: "pdf",
  },
];

const UTILITY_ITEMS: NavItem[] = [
  { id: "templates", label: "Kho mẫu nội bộ", icon: LayoutTemplate },
  { id: "settings", label: "Cài đặt", icon: Settings },
];

function BrandLogo() {
  return (
    <svg
      width="30"
      height="30"
      viewBox="0 0 32 32"
      fill="none"
      xmlns="http://www.w3.org/2000/svg"
      className="shrink-0"
      aria-hidden="true"
    >
      <rect width="32" height="32" rx="8" fill="#2563EB" />
      <path
        d="M9.5 7.5C9.5 6.95 9.95 6.5 10.5 6.5H18.2L22.5 10.8V24.5C22.5 25.05 22.05 25.5 21.5 25.5H10.5C9.95 25.5 9.5 25.05 9.5 24.5V7.5Z"
        fill="#FFFFFF"
      />
      <path d="M18.2 6.5V10.8H22.5L18.2 6.5Z" fill="#BFDBFE" />
      <path
        d="M12.8 14.5L16 21L19.2 14.5"
        stroke="#2563EB"
        strokeWidth="2.1"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  );
}

export function Sidebar() {
  const activeView = useAppStore((s) => s.activeView);
  const sidebarCollapsed = useAppStore((s) => s.sidebarCollapsed);
  const openTabs = useAppStore((s) => s.openTabs);
  const setActiveView = useAppStore((s) => s.setActiveView);
  const toggleSidebar = useAppStore((s) => s.toggleSidebar);

  const countTabs = (moduleType?: ModuleType) => {
    if (!moduleType) return 0;
    return openTabs.filter((t) => t.moduleType === moduleType).length;
  };

  const renderItem = (item: NavItem) => {
    const Icon = item.icon;
    const isActive = activeView === item.id;
    const tabCount = countTabs(item.moduleType);

    return (
      <button
        key={item.id}
        type="button"
        onClick={() => setActiveView(item.id)}
        title={sidebarCollapsed ? item.label : undefined}
        className={`group relative w-full flex items-center gap-2.5 rounded-lg transition-colors duration-150 ${
          sidebarCollapsed ? "justify-center h-10 px-0" : "h-9 px-3"
        } ${
          isActive
            ? "bg-blue-50 text-workspace-primary font-semibold"
            : "text-workspace-muted hover:text-workspace-ink hover:bg-slate-100 font-medium"
        }`}
      >
        {isActive && (
          <span className="absolute left-0 top-1.5 bottom-1.5 w-[3px] rounded-r bg-workspace-primary" />
        )}
        <Icon className="w-[18px] h-[18px] shrink-0" strokeWidth={isActive ? 2.2 : 1.9} />
        {!sidebarCollapsed && (
          <>
            <span className="text-[13px] truncate flex-1 text-left">
              {item.label}
            </span>
            {tabCount > 0 ? (
              <span
                className={`inline-flex items-center justify-center min-w-[20px] h-5 px-1.5 rounded-full text-[11px] font-semibold ${
                  isActive
                    ? "bg-workspace-primary text-white"
                    : "bg-slate-200 text-workspace-ink"
                }`}
              >
                {tabCount}
              </span>
            ) : item.hint ? (
              <span className="text-[10px] font-semibold text-slate-400">
                {item.hint}
              </span>
            ) : null}
          </>
        )}
        {sidebarCollapsed && tabCount > 0 && (
          <span className="absolute top-1.5 right-2 w-2 h-2 rounded-full bg-workspace-primary ring-2 ring-white" />
        )}
      </button>
    );
  };

  return (
    <aside
      className={`no-print shrink-0 flex flex-col bg-white border-r border-workspace-border transition-[width] duration-200 select-none ${
        sidebarCollapsed ? "w-[68px]" : "w-60"
      }`}
    >
      {/* Logo & collapse toggle */}
      <div
        className={`h-14 flex items-center border-b border-workspace-border ${
          sidebarCollapsed ? "justify-center px-2" : "justify-between px-3.5"
        }`}
      >
        {!sidebarCollapsed ? (
          <div className="flex items-center gap-2.5 min-w-0">
            <BrandLogo />
            <div className="leading-tight min-w-0">
              <div className="text-[15px] font-bold tracking-tight text-workspace-ink">
                VN-Office
              </div>
              <div className="text-[10px] font-medium text-workspace-muted truncate">
                Digital Workspace
              </div>
            </div>
          </div>
        ) : (
          <button
            type="button"
            onClick={toggleSidebar}
            title="Mở rộng thanh bên (Ctrl+B)"
            className="flex items-center justify-center"
          >
            <BrandLogo />
          </button>
        )}

        {!sidebarCollapsed && (
          <button
            type="button"
            onClick={toggleSidebar}
            title="Thu gọn thanh bên (Ctrl+B)"
            aria-label="Thu gọn thanh bên"
            className="p-1.5 rounded-md text-slate-400 hover:text-workspace-ink hover:bg-slate-100 transition-colors"
          >
            <PanelLeftClose className="w-4 h-4" />
          </button>
        )}
      </div>

      {/* Navigation */}
      <nav className="flex-1 overflow-y-auto px-2.5 py-3 flex flex-col gap-5">
        <div className="flex flex-col gap-0.5">
          {PRIMARY_ITEMS.map(renderItem)}
        </div>

        <div className="flex flex-col gap-0.5">
          {!sidebarCollapsed && (
            <div className="px-3 pb-1 text-[10px] font-semibold uppercase tracking-wider text-slate-400">
              Ứng dụng
            </div>
          )}
          {MODULE_ITEMS.map(renderItem)}
        </div>

        <div className="flex flex-col gap-0.5">
          {!sidebarCollapsed && (
            <div className="px-3 pb-1 text-[10px] font-semibold uppercase tracking-wider text-slate-400">
              Tiện ích
            </div>
          )}
          {UTILITY_ITEMS.map(renderItem)}
        </div>
      </nav>

      {/* Bottom offline badge & expand button */}
      <div className="border-t border-workspace-border p-2.5 flex flex-col gap-2">
        {sidebarCollapsed ? (
          <button
            type="button"
            onClick={toggleSidebar}
            title="Mở rộng thanh bên (Ctrl+B)"
            aria-label="Mở rộng thanh bên"
            className="w-full h-9 flex items-center justify-center rounded-lg text-slate-400 hover:text-workspace-ink hover:bg-slate-100 transition-colors"
          >
            <PanelLeftOpen className="w-4 h-4" />
          </button>
        ) : (
          <div className="flex items-center justify-between px-2.5 py-2 rounded-lg bg-slate-50 border border-slate-200/80">
            <div className="flex items-center gap-2 min-w-0">
              <span className="w-2 h-2 rounded-full bg-status-success shrink-0" />
              <span className="text-xs font-medium text-workspace-ink truncate">
                Offline 100%
              </span>
            </div>
            <span className="text-[10px] font-semibold text-slate-400">
              v0.1
            </span>
          </div>
        )}
      </div>
    </aside>
  );
}
