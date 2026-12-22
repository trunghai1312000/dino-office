import { useRef, type MouseEvent, type ReactNode } from "react";

export type SpotlightColor = "blue" | "emerald" | "rose";

interface SpotlightCardProps {
  glowColor?: SpotlightColor;
  onClick?: () => void;
  className?: string;
  children: ReactNode;
}

const GLOW_RGBA: Record<SpotlightColor, string> = {
  blue: "rgba(59, 130, 246, 0.14)",
  emerald: "rgba(16, 185, 129, 0.14)",
  rose: "rgba(244, 63, 94, 0.14)",
};

export function SpotlightCard({
  glowColor = "blue",
  onClick,
  className = "",
  children,
}: SpotlightCardProps) {
  const ref = useRef<HTMLButtonElement | null>(null);

  const handleMouseMove = (e: MouseEvent<HTMLButtonElement>) => {
    const el = ref.current;
    if (!el) return;
    const rect = el.getBoundingClientRect();
    el.style.setProperty("--spot-x", `${e.clientX - rect.left}px`);
    el.style.setProperty("--spot-y", `${e.clientY - rect.top}px`);
  };

  return (
    <button
      ref={ref}
      type="button"
      onClick={onClick}
      onMouseMove={handleMouseMove}
      className={`group relative overflow-hidden text-left bg-white border border-workspace-border rounded-xl p-5 shadow-card transition-all duration-150 flex flex-col gap-3 ${className}`}
    >
      <span
        aria-hidden="true"
        className="pointer-events-none absolute inset-0 opacity-0 group-hover:opacity-100 transition-opacity duration-200"
        style={{
          background: `radial-gradient(240px circle at var(--spot-x, 50%) var(--spot-y, 50%), ${GLOW_RGBA[glowColor]}, transparent 70%)`,
        }}
      />
      <div className="relative z-10 flex flex-col gap-3 flex-1 w-full">
        {children}
      </div>
    </button>
  );
}
