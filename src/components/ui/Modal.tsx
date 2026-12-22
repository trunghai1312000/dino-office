import { useEffect, type ReactNode } from "react";
import { createPortal } from "react-dom";
import { X } from "lucide-react";

interface ModalProps {
  open: boolean;
  title: string;
  description?: string;
  size?: "md" | "lg";
  onClose: () => void;
  footer?: ReactNode;
  children?: ReactNode;
}

export function Modal({
  open,
  title,
  description,
  size = "md",
  onClose,
  footer,
  children,
}: ModalProps) {
  useEffect(() => {
    if (!open) return;
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === "Escape") onClose();
    };
    window.addEventListener("keydown", handleKey);
    return () => window.removeEventListener("keydown", handleKey);
  }, [open, onClose]);

  if (!open) return null;

  return createPortal(
    <div
      className="fixed inset-0 z-[100] flex items-center justify-center bg-slate-900/40 backdrop-blur-[1px] p-4"
      role="dialog"
      aria-modal="true"
      aria-labelledby="vn-modal-title"
      onClick={onClose}
    >
      <div
        className={`vn-modal-panel w-full ${size === "lg" ? "max-w-2xl" : "max-w-md"} max-h-[88vh] flex flex-col rounded-xl bg-white border border-workspace-border shadow-2xl overflow-hidden`}
        onClick={(e) => e.stopPropagation()}
      >
        <div className="shrink-0 flex items-start justify-between gap-3 px-5 pt-5 pb-3">
          <div>
            <h3
              id="vn-modal-title"
              className="text-base font-semibold text-workspace-ink"
            >
              {title}
            </h3>
            {description && (
              <p className="mt-1 text-sm text-workspace-muted">{description}</p>
            )}
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Đóng hộp thoại"
            className="p-1 rounded-md text-slate-400 hover:text-workspace-ink hover:bg-slate-100 transition-colors"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {children && (
          <div className="px-5 py-2 overflow-y-auto flex-1 min-h-0">
            {children}
          </div>
        )}

        {footer && (
          <div className="shrink-0 flex items-center justify-end gap-2 px-5 py-4 mt-2 bg-slate-50 border-t border-workspace-border">
            {footer}
          </div>
        )}
      </div>
    </div>,
    document.body
  );
}
