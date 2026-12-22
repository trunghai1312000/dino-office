import type { ReactNode } from "react";
import {
  AlertTriangle,
  CheckCircle2,
  Info,
  X,
  XCircle,
} from "lucide-react";
import { useAppStore } from "@/store/useAppStore";
import type { ToastVariant } from "@/types";

const VARIANT_CONFIG: Record<
  ToastVariant,
  { border: string; iconBg: string; icon: ReactNode }
> = {
  success: {
    border: "border-l-status-success",
    iconBg: "text-status-success",
    icon: <CheckCircle2 className="w-5 h-5" />,
  },
  warning: {
    border: "border-l-status-warning",
    iconBg: "text-status-warning",
    icon: <AlertTriangle className="w-5 h-5" />,
  },
  danger: {
    border: "border-l-status-danger",
    iconBg: "text-status-danger",
    icon: <XCircle className="w-5 h-5" />,
  },
  info: {
    border: "border-l-workspace-primary",
    iconBg: "text-workspace-primary",
    icon: <Info className="w-5 h-5" />,
  },
};

export function ToastContainer() {
  const toasts = useAppStore((s) => s.toasts);
  const dismissToast = useAppStore((s) => s.dismissToast);

  if (toasts.length === 0) return null;

  return (
    <div
      className="no-print fixed bottom-4 right-4 z-50 flex flex-col gap-2 w-full max-w-sm pointer-events-none"
      aria-live="polite"
    >
      {toasts.map((toast) => {
        const cfg = VARIANT_CONFIG[toast.variant];
        return (
          <div
            key={toast.id}
            className={`vn-toast-item pointer-events-auto flex items-start gap-3 bg-white border border-workspace-border border-l-4 ${cfg.border} rounded-lg shadow-lg px-3.5 py-3 transition-all`}
          >
            <span className={`shrink-0 mt-0.5 ${cfg.iconBg}`}>{cfg.icon}</span>
            <div className="min-w-0 flex-1">
              <p className="text-sm font-semibold text-workspace-ink leading-snug">
                {toast.title}
              </p>
              {toast.description && (
                <p className="mt-0.5 text-xs text-workspace-muted leading-relaxed break-words">
                  {toast.description}
                </p>
              )}
            </div>
            <button
              type="button"
              onClick={() => dismissToast(toast.id)}
              aria-label="Đóng thông báo"
              className="shrink-0 p-0.5 rounded text-slate-400 hover:text-workspace-ink hover:bg-slate-100"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        );
      })}
    </div>
  );
}
