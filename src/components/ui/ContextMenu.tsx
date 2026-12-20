import { useEffect, useLayoutEffect, useRef, useState, type ReactNode } from "react";

export interface ContextMenuEntry {
  id: string;
  label?: string;
  icon?: ReactNode;
  shortcut?: string;
  disabled?: boolean;
  danger?: boolean;
  active?: boolean;
  divider?: boolean;
  header?: string;
  onClick?: () => void;
}

interface ContextMenuProps {
  open: boolean;
  x: number;
  y: number;
  items: ContextMenuEntry[];
  onClose: () => void;
}

export function ContextMenu({ open, x, y, items, onClose }: ContextMenuProps) {
  const menuRef = useRef<HTMLDivElement | null>(null);
  const [pos, setPos] = useState({ left: x, top: y });

  useLayoutEffect(() => {
    if (!open || !menuRef.current) return;
    const rect = menuRef.current.getBoundingClientRect();
    const pad = 8;
    const maxLeft = Math.max(pad, window.innerWidth - rect.width - pad);
    const maxTop = Math.max(pad, window.innerHeight - rect.height - pad);
    setPos({
      left: Math.min(Math.max(pad, x), maxLeft),
      top: Math.min(Math.max(pad, y), maxTop),
    });
  }, [open, x, y, items.length]);

  useEffect(() => {
    if (!open) return;
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === "Escape") onClose();
    };
    const handleDown = (e: MouseEvent) => {
      if (menuRef.current && !menuRef.current.contains(e.target as Node)) {
        onClose();
      }
    };
    const handleScroll = () => onClose();
    window.addEventListener("keydown", handleKey);
    window.addEventListener("mousedown", handleDown);
    window.addEventListener("resize", handleScroll);
    return () => {
      window.removeEventListener("keydown", handleKey);
      window.removeEventListener("mousedown", handleDown);
      window.removeEventListener("resize", handleScroll);
    };
  }, [open, onClose]);

  if (!open || items.length === 0) return null;

  return (
    <div
      ref={menuRef}
      role="menu"
      style={{ left: `${pos.left}px`, top: `${pos.top}px` }}
      className="no-print fixed z-[90] min-w-[230px] max-w-[300px] max-h-[82vh] overflow-y-auto rounded-xl bg-white border border-workspace-border shadow-xl py-1.5 text-xs select-none"
      onContextMenu={(e) => e.preventDefault()}
    >
      {items.map((item) => {
        if (item.divider) {
          return (
            <div key={item.id} className="my-1 border-t border-slate-100" />
          );
        }
        if (item.header) {
          return (
            <div
              key={item.id}
              className="px-3 pt-1 pb-0.5 text-[10px] font-semibold uppercase tracking-wider text-slate-400"
            >
              {item.header}
            </div>
          );
        }
        return (
          <button
            key={item.id}
            type="button"
            role="menuitem"
            disabled={item.disabled}
            onClick={() => {
              if (item.disabled) return;
              onClose();
              item.onClick?.();
            }}
            className={`w-full px-3 py-1.5 flex items-center justify-between gap-3 text-left transition-colors disabled:opacity-40 disabled:cursor-not-allowed ${
              item.danger
                ? "text-status-danger hover:bg-red-50"
                : item.active
                  ? "bg-blue-50 text-workspace-primary font-semibold"
                  : "text-workspace-ink hover:bg-slate-100/90"
            }`}
          >
            <span className="flex items-center gap-2 min-w-0">
              {item.icon && (
                <span className="w-4 h-4 flex items-center justify-center shrink-0 opacity-80">
                  {item.icon}
                </span>
              )}
              <span className="truncate">{item.label}</span>
            </span>
            {item.shortcut && (
              <span className="text-[10px] font-medium text-slate-400 shrink-0 tabular-nums">
                {item.shortcut}
              </span>
            )}
          </button>
        );
      })}
    </div>
  );
}
