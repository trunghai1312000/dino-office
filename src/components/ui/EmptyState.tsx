import type { ReactNode } from "react";
import { EmptyThemeArtwork } from "@/components/ui/ThemeArtwork";
import { useAppStore } from "@/store/useAppStore";

interface EmptyStateProps {
  icon: ReactNode;
  title: string;
  description: string;
  action?: ReactNode;
  className?: string;
}

export function EmptyState({
  icon,
  title,
  description,
  action,
  className = "",
}: EmptyStateProps) {
  const visualTheme = useAppStore((s) => s.visualTheme);

  return (
    <div
      className={`relative overflow-hidden flex flex-col items-center justify-center text-center py-12 px-6 rounded-xl border border-dashed border-slate-300 bg-white ${className}`}
    >
      <EmptyThemeArtwork visualTheme={visualTheme} />
      <div className="relative z-10 w-12 h-12 rounded-xl bg-blue-50 text-workspace-primary flex items-center justify-center mb-4">
        {icon}
      </div>
      <h3 className="relative z-10 text-base font-semibold text-workspace-ink">
        {title}
      </h3>
      <p className="relative z-10 mt-1.5 max-w-md text-sm text-workspace-muted">
        {description}
      </p>
      {action && (
        <div className="relative z-10 mt-5 flex items-center gap-2.5">
          {action}
        </div>
      )}
    </div>
  );
}
