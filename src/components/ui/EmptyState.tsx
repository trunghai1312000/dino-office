import type { ReactNode } from "react";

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
  return (
    <div
      className={`flex flex-col items-center justify-center text-center py-12 px-6 rounded-xl border border-dashed border-slate-300 bg-white ${className}`}
    >
      <div className="w-12 h-12 rounded-xl bg-blue-50 text-workspace-primary flex items-center justify-center mb-4">
        {icon}
      </div>
      <h3 className="text-base font-semibold text-workspace-ink">{title}</h3>
      <p className="mt-1.5 max-w-md text-sm text-workspace-muted">
        {description}
      </p>
      {action && <div className="mt-5 flex items-center gap-2.5">{action}</div>}
    </div>
  );
}
