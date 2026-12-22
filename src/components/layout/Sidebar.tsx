import { useRef, useState, type MouseEvent } from "react";
import {
  CalendarClock,
  FileSearch,
  FileText,
  Home,
  LayoutTemplate,
  Moon,
  PanelLeftClose,
  PanelLeftOpen,
  Settings,
  Sun,
  Table2,
} from "lucide-react";
import { SidebarThemeArtwork } from "@/components/ui/ThemeArtwork";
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
  { id: "reports", label: "Lịch & Báo cáo", icon: CalendarClock },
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
  { id: "templates", label: "Kho mẫu của tôi", icon: LayoutTemplate },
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
  const theme = useAppStore((s) => s.theme);
  const toggleTheme = useAppStore((s) => s.toggleTheme);
  const visualTheme = useAppStore((s) => s.visualTheme);
  const overdueCount = useAppStore((s) => s.reportsOverview.overdueCount);
  const dueSoonCount = useAppStore((s) => s.reportsOverview.dueSoonCount);
  const reportsAlertCount = overdueCount + dueSoonCount;

  const dockNavRef = useRef<HTMLElement | null>(null);
  const dockItemRefs = useRef<Record<string, HTMLButtonElement | null>>({});
  const [dockMouseY, setDockMouseY] = useState<number | null>(null);

  const countTabs = (moduleType?: ModuleType) => {
    if (!moduleType) return 0;
    return openTabs.filter((t) => t.moduleType === moduleType).length;
  };

  const getBadgeCount = (item: NavItem) => {
    if (item.id === "reports") return reportsAlertCount;
    return countTabs(item.moduleType);
  };

  const getDockScale = (id: string): number => {
    if (dockMouseY === null) return 1;
    const el = dockItemRefs.current[id];
    if (!el) return 1;
    const rect = el.getBoundingClientRect();
    const centerY = rect.top + rect.height / 2;
    const dist = Math.abs(dockMouseY - centerY);
    const radius = 92;
    if (dist >= radius) return 1;
    return 1 + 0.3 * (1 - dist / radius);
  };

  const handleDockMouseMove = (e: MouseEvent<HTMLElement>) => {
    setDockMouseY(e.clientY);
  };

  const handleDockMouseLeave = () => {
    setDockMouseY(null);
  };

  const renderExpandedItem = (item: NavItem) => {
    const Icon = item.icon;
    const isActive = activeView === item.id;
    const badgeCount = getBadgeCount(item);
    const isReportAlert = item.id === "reports" && badgeCount > 0;

    return (
      <button
        key={item.id}
        type="button"
        onClick={() => setActiveView(item.id)}
        className={`group relative w-full flex items-center gap-2.5 rounded-lg transition-colors duration-150 h-9 px-3 ${
          isActive
            ? "bg-blue-50 text-workspace-primary font-semibold"
            : "text-workspace-muted hover:text-workspace-ink hover:bg-slate-100 font-medium"
        }`}
      >
        {isActive && (
          <span className="absolute left-0 top-1.5 bottom-1.5 w-[3px] rounded-r bg-workspace-primary" />
        )}
        <Icon className="w-[18px] h-[18px] shrink-0" strokeWidth={isActive ? 2.2 : 1.9} />
        <span className="text-[13px] truncate flex-1 text-left">
          {item.label}
        </span>
        {badgeCount > 0 ? (
          <span
            className={`inline-flex items-center justify-center min-w-[20px] h-5 px-1.5 rounded-full text-[11px] font-semibold tabular-nums ${
              isReportAlert
                ? overdueCount > 0
                  ? "bg-red-50 text-red-700 border border-red-200"
                  : "bg-amber-50 text-amber-800 border border-amber-200"
                : isActive
                  ? "bg-workspace-primary text-white"
                  : "bg-slate-200 text-workspace-ink"
            }`}
          >
            {badgeCount}
          </span>
        ) : item.hint ? (
          <span className="text-[10px] font-semibold text-workspace-muted">
            {item.hint}
          </span>
        ) : null}
      </button>
    );
  };

  const renderDockItem = (item: NavItem) => {
    const Icon = item.icon;
    const isActive = activeView === item.id;
    const badgeCount = getBadgeCount(item);
    const isReportAlert = item.id === "reports" && badgeCount > 0;
    const scale = getDockScale(item.id);

    return (
      <div key={item.id} className="group/dock relative flex items-center justify-center">
        <button
          ref={(node) => {
            dockItemRefs.current[item.id] = node;
          }}
          type="button"
          onClick={() => setActiveView(item.id)}
          aria-label={item.label}
          style={{
            transform: `scale(${scale.toFixed(3)}) translateX(${((scale - 1) * 14).toFixed(1)}px)`,
          }}
          className={`relative w-10 h-10 flex items-center justify-center rounded-xl transition-[transform,background-color,color,box-shadow] duration-150 ease-out origin-left ${
            isActive
              ? "bg-blue-50 text-workspace-primary shadow-sm ring-1 ring-blue-200/80"
              : "text-workspace-muted hover:text-workspace-ink hover:bg-slate-100"
          }`}
        >
          {isActive && (
            <span className="absolute -left-2 top-2 bottom-2 w-[3px] rounded-r bg-workspace-primary" />
          )}
          <Icon className="w-[18px] h-[18px] shrink-0" strokeWidth={isActive ? 2.2 : 1.9} />
          {badgeCount > 0 && (
            <span
              className={`absolute top-1.5 right-1.5 w-2 h-2 rounded-full ring-2 ring-white ${
                isReportAlert
                  ? overdueCount > 0
                    ? "bg-status-danger"
                    : "bg-status-warning"
                  : "bg-workspace-primary"
              }`}
            />
          )}
        </button>

        <div
          role="tooltip"
          className="vn-dock-tooltip pointer-events-none opacity-0 -translate-x-1 group-hover/dock:opacity-100 group-hover/dock:translate-x-0 group-focus-within/dock:opacity-100 group-focus-within/dock:translate-x-0 transition-all duration-150 absolute left-full ml-3.5 top-1/2 -translate-y-1/2 z-50 px-2.5 py-1.5 rounded-lg bg-slate-900 text-white border border-slate-700/60 shadow-lg text-xs font-medium whitespace-nowrap flex items-center gap-2"
        >
          <span>{item.label}</span>
          {badgeCount > 0 && (
            <span
              className={`inline-flex items-center justify-center min-w-[18px] h-[18px] px-1 rounded-full text-[10px] font-semibold tabular-nums ${
                isReportAlert
                  ? overdueCount > 0
                    ? "bg-status-danger text-white"
                    : "bg-status-warning text-slate-900"
                  : "bg-workspace-primary text-white"
              }`}
            >
              {badgeCount}
            </span>
          )}
        </div>
      </div>
    );
  };

  if (sidebarCollapsed) {
    return (
      <aside className="no-print relative z-30 shrink-0 w-[76px] flex flex-col items-center py-2.5 px-2 bg-workspace-bg border-r border-workspace-border overflow-visible select-none">
        <div className="flex-1 w-full flex flex-col items-center rounded-2xl bg-white border border-workspace-border shadow-card py-2.5 overflow-visible">
          {/* Brand Logo (expand trigger) */}
          <div className="group/dock relative pb-2.5 mb-1.5 border-b border-workspace-border w-full flex justify-center">
            <button
              type="button"
              onClick={toggleSidebar}
              aria-label="Mở rộng thanh bên"
              className="flex items-center justify-center rounded-xl transition-transform duration-150 hover:scale-105"
            >
              <BrandLogo />
            </button>
            <div
              role="tooltip"
              className="vn-dock-tooltip pointer-events-none opacity-0 -translate-x-1 group-hover/dock:opacity-100 group-hover/dock:translate-x-0 transition-all duration-150 absolute left-full ml-3.5 top-1/2 -translate-y-1/2 z-50 px-2.5 py-1.5 rounded-lg bg-slate-900 text-white border border-slate-700/60 shadow-lg text-xs font-medium whitespace-nowrap"
            >
              Mở rộng thanh bên (Ctrl+B)
            </div>
          </div>

          {/* Magnify Dock Nav */}
          <nav
            ref={dockNavRef}
            onMouseMove={handleDockMouseMove}
            onMouseLeave={handleDockMouseLeave}
            className="flex-1 w-full flex flex-col items-center gap-1.5 py-2 overflow-visible"
          >
            {PRIMARY_ITEMS.map(renderDockItem)}

            <div className="w-6 h-px bg-workspace-border my-1" />
            {MODULE_ITEMS.map(renderDockItem)}

            <div className="w-6 h-px bg-workspace-border my-1" />
            {UTILITY_ITEMS.map(renderDockItem)}
          </nav>

          {/* Bottom Dock Actions */}
          <div className="pt-2.5 mt-1 border-t border-workspace-border w-full flex flex-col items-center gap-1.5 overflow-visible">
            <div className="group/dock relative flex justify-center">
              <button
                type="button"
                onClick={toggleTheme}
                aria-label={theme === "dark" ? "Chuyển sang chế độ sáng" : "Chuyển sang chế độ tối"}
                className="w-10 h-10 flex items-center justify-center rounded-xl text-slate-500 hover:text-workspace-ink hover:bg-slate-100 transition-transform duration-150 hover:scale-110"
              >
                {theme === "dark" ? (
                  <Sun className="w-4 h-4 text-amber-400" />
                ) : (
                  <Moon className="w-4 h-4" />
                )}
              </button>
              <div
                role="tooltip"
                className="vn-dock-tooltip pointer-events-none opacity-0 -translate-x-1 group-hover/dock:opacity-100 group-hover/dock:translate-x-0 transition-all duration-150 absolute left-full ml-3.5 top-1/2 -translate-y-1/2 z-50 px-2.5 py-1.5 rounded-lg bg-slate-900 text-white border border-slate-700/60 shadow-lg text-xs font-medium whitespace-nowrap"
              >
                {theme === "dark" ? "Chuyển sang chế độ sáng" : "Chuyển sang chế độ tối"}
              </div>
            </div>

            <div className="group/dock relative flex justify-center">
              <button
                type="button"
                onClick={toggleSidebar}
                aria-label="Mở rộng thanh bên"
                className="w-10 h-10 flex items-center justify-center rounded-xl text-slate-400 hover:text-workspace-ink hover:bg-slate-100 transition-transform duration-150 hover:scale-110"
              >
                <PanelLeftOpen className="w-4 h-4" />
              </button>
              <div
                role="tooltip"
                className="vn-dock-tooltip pointer-events-none opacity-0 -translate-x-1 group-hover/dock:opacity-100 group-hover/dock:translate-x-0 transition-all duration-150 absolute left-full ml-3.5 top-1/2 -translate-y-1/2 z-50 px-2.5 py-1.5 rounded-lg bg-slate-900 text-white border border-slate-700/60 shadow-lg text-xs font-medium whitespace-nowrap"
              >
                Mở rộng thanh bên (Ctrl+B)
              </div>
            </div>
          </div>
        </div>
      </aside>
    );
  }

  return (
    <aside className="no-print shrink-0 flex flex-col bg-white border-r border-workspace-border transition-[width] duration-200 select-none w-60">
      {/* Logo & collapse toggle */}
      <div className="h-14 flex items-center justify-between px-3.5 border-b border-workspace-border">
        <div className="flex items-center gap-2.5 min-w-0">
          <BrandLogo />
          <div className="leading-tight min-w-0">
            <div className="text-[15px] font-bold tracking-tight text-workspace-ink">
              VN-Office
            </div>
            <div className="text-[10px] font-medium text-workspace-muted truncate">
              Bộ ứng dụng văn phòng
            </div>
          </div>
        </div>

        <button
          type="button"
          onClick={toggleSidebar}
          title="Thu gọn thanh bên (Ctrl+B)"
          aria-label="Thu gọn thanh bên"
          className="p-1.5 rounded-md text-slate-400 hover:text-workspace-ink hover:bg-slate-100 transition-colors"
        >
          <PanelLeftClose className="w-4 h-4" />
        </button>
      </div>

      {/* Navigation with dedicated lower area for Vietnam bronze drum motif */}
      <div className="relative flex-1 min-h-0 flex flex-col overflow-hidden">
        <nav className="relative z-10 flex-1 overflow-y-auto px-2.5 py-3 flex flex-col gap-5">
          <div className="flex flex-col gap-0.5">
            {PRIMARY_ITEMS.map(renderExpandedItem)}
          </div>

          <div className="flex flex-col gap-0.5">
            <div className="px-3 pb-1 text-[10px] font-semibold uppercase tracking-wider text-workspace-muted">
              Ứng dụng
            </div>
            {MODULE_ITEMS.map(renderExpandedItem)}
          </div>

          <div className="flex flex-col gap-0.5">
            <div className="px-3 pb-1 text-[10px] font-semibold uppercase tracking-wider text-workspace-muted">
              Tiện ích
            </div>
            {UTILITY_ITEMS.map(renderExpandedItem)}
          </div>
        </nav>

        <SidebarThemeArtwork visualTheme={visualTheme} />
      </div>

      {/* Bottom tactile Sun/Moon theme switch */}
      <div className="border-t border-workspace-border p-2.5">
        <div className="w-full flex items-center justify-between px-2.5 py-2 rounded-lg bg-slate-50 border border-slate-200/80">
          <div className="flex items-center gap-2 min-w-0">
            <button
              type="button"
              role="switch"
              aria-checked={theme === "dark"}
              aria-label={theme === "dark" ? "Chuyển sang chế độ sáng" : "Chuyển sang chế độ tối"}
              onClick={toggleTheme}
              className={`relative inline-flex h-6 w-11 shrink-0 cursor-pointer items-center rounded-full border transition-colors duration-200 focus:outline-none focus-visible:ring-2 focus-visible:ring-workspace-primary/40 ${
                theme === "dark"
                  ? "bg-workspace-primary border-workspace-primary"
                  : "bg-slate-200 border-slate-300"
              }`}
            >
              <span
                className={`pointer-events-none inline-flex h-4 w-4 items-center justify-center rounded-full bg-white shadow-sm transform transition-transform duration-200 ${
                  theme === "dark" ? "translate-x-[22px]" : "translate-x-[3px]"
                }`}
              >
                {theme === "dark" ? (
                  <Moon className="w-2.5 h-2.5 text-workspace-primary" />
                ) : (
                  <Sun className="w-2.5 h-2.5 text-amber-500" />
                )}
              </span>
            </button>
            <span className="text-xs font-medium text-workspace-ink truncate">
              {theme === "dark" ? "Giao diện tối" : "Giao diện sáng"}
            </span>
          </div>
          <span className="text-[10px] font-semibold text-workspace-muted">
            v1.0
          </span>
        </div>
      </div>
    </aside>
  );
}
