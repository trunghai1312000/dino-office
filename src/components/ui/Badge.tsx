import type { ReactNode } from "react";
import type { ModuleType } from "@/types";

type BadgeVariant =
  | "docx"
  | "xlsx"
  | "pdf"
  | "success"
  | "warning"
  | "danger"
  | "neutral"
  | "primary";

interface BadgeProps {
  variant?: BadgeVariant;
  children: ReactNode;
  className?: string;
}

const BADGE_CLASSES: Record<BadgeVariant, string> = {
  docx: "bg-blue-50 text-blue-700 border-blue-200",
  xlsx: "bg-emerald-50 text-emerald-700 border-emerald-200",
  pdf: "bg-rose-50 text-rose-700 border-rose-200",
  success: "bg-green-50 text-green-700 border-green-200",
  warning: "bg-amber-50 text-amber-700 border-amber-200",
  danger: "bg-red-50 text-red-700 border-red-200",
  primary: "bg-blue-50 text-workspace-primary border-blue-200",
  neutral: "bg-slate-100 text-workspace-muted border-slate-200",
};

export function Badge({
  variant = "neutral",
  children,
  className = "",
}: BadgeProps) {
  return (
    <span
      className={`inline-flex items-center px-2 py-0.5 text-[11px] font-semibold rounded-md border whitespace-nowrap ${BADGE_CLASSES[variant]} ${className}`}
    >
      {children}
    </span>
  );
}

export function ModuleBadge({ type }: { type: ModuleType }) {
  return <Badge variant={type}>{type.toUpperCase()}</Badge>;
}
