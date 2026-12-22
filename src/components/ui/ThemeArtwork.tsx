import { BronzeDrum } from "@/components/sen/bronze-drum";
import { PowerLines } from "@/components/sen/power-lines";
import type { VisualTheme } from "@/store/useAppStore";

export interface VisualThemeOption {
  id: VisualTheme;
  label: string;
  description: string;
}

export const VISUAL_THEME_OPTIONS: VisualThemeOption[] = [
  {
    id: "default",
    label: "Mặc định",
    description: "Giao diện phẳng hiện đại, tối giản, không họa tiết trang trí",
  },
  {
    id: "vn",
    label: "Việt Nam",
    description:
      "Trống đồng Đông Sơn ở màn hình trống và khi chờ, dây điện phố Việt & chim sẻ tương tác ở Trang chủ, kèm lịch Âm/Dương",
  },
];

/**
 * The VN theme keeps the Sidebar clean. Still exported so the Sidebar needs no change.
 */
export function SidebarThemeArtwork(_props: { visualTheme: VisualTheme }) {
  return null;
}

/**
 * SenUI PowerLines on the right of the Hero Banner, fading out before the text.
 */
export function HeroThemeArtwork({ visualTheme }: { visualTheme: VisualTheme }) {
  if (visualTheme === "default") return null;

  return (
    <div
      aria-hidden="true"
      className="pointer-events-none select-none absolute inset-0 overflow-hidden"
    >
      <div
        className="absolute inset-0 opacity-60 dark:opacity-100"
        style={{
          background:
            "radial-gradient(ellipse 46% 65% at 62% 38%, rgba(217, 119, 6, 0.08), transparent 70%)",
        }}
      />
      <div className="absolute top-0 bottom-0 left-0 right-0 lg:right-[280px] 2xl:right-[330px] text-slate-700/20 dark:text-slate-100/[0.24]">
        <PowerLines
          lines={8}
          wind={0.4}
          birds={4}
          style={{
            maskImage:
              "linear-gradient(to right, transparent 28%, #000 50%, #000 94%, transparent 100%)",
            WebkitMaskImage:
              "linear-gradient(to right, transparent 28%, #000 50%, #000 94%, transparent 100%)",
          }}
        />
      </div>
    </div>
  );
}

/**
 * A quarter of the BronzeDrum in the bottom-right corner of EmptyState.
 */
export function EmptyThemeArtwork({ visualTheme }: { visualTheme: VisualTheme }) {
  if (visualTheme === "default") return null;

  return (
    <div
      aria-hidden="true"
      className="pointer-events-none select-none absolute inset-0 overflow-hidden rounded-[inherit] text-amber-700/20 dark:text-[#d4a94e]/[0.18]"
    >
      <BronzeDrum size={400} spin={false} style={{ position: "absolute", right: -200, bottom: -200 }} />
    </div>
  );
}

/**
 * Loading indicator: a turning BronzeDrum for VN, a plain ring otherwise.
 */
export function ThemeLoader({ visualTheme, label = "Đang tải" }: { visualTheme: VisualTheme; label?: string }) {
  if (visualTheme === "default") {
    return (
      <span role="status" aria-label={label}
        className="inline-block size-8 animate-spin rounded-full border-2 border-workspace-border border-t-workspace-primary" />
    );
  }

  return <BronzeDrum size={64} speed={6} ariaLabel={label} className="text-amber-700 dark:text-[#d4a94e]" />;
}

export function ThemePreviewThumb({ visualTheme }: { visualTheme: VisualTheme }) {
  return (
    <div className="relative w-full h-20 rounded-lg overflow-hidden border border-workspace-border bg-slate-50 flex">
      {/* Mini sidebar strip */}
      <div className="relative w-10 shrink-0 border-r border-workspace-border bg-white/70 dark:bg-slate-900/50 overflow-hidden flex flex-col gap-1 p-1.5">
        <span className="h-1.5 w-full rounded bg-workspace-primary/40" />
        <span className="h-1 w-4/5 rounded bg-slate-300 dark:bg-slate-600" />
        <span className="h-1 w-3/4 rounded bg-slate-200 dark:bg-slate-700" />
      </div>

      {/* Mini hero area */}
      <div className="relative flex-1 flex items-center justify-between px-3 overflow-hidden">
        {visualTheme === "vn" && (
          <div className="pointer-events-none absolute -right-6 -bottom-6 text-amber-600/60 dark:text-[#d4a94e]/60">
            <BronzeDrum size={48} spin={false} />
          </div>
        )}
        <div className="relative z-10 flex flex-col gap-1.5 w-20">
          <span className="h-2.5 w-20 rounded bg-slate-300 dark:bg-slate-600" />
          <span className="h-1.5 w-16 rounded-full bg-slate-200 dark:bg-slate-700" />
          <span className="mt-1 h-3 w-12 rounded bg-workspace-primary/85" />
        </div>

        {visualTheme === "vn" ? (
          <>
            <div className="pointer-events-none absolute inset-0 text-slate-600/40 dark:text-slate-200/[0.45]">
              <PowerLines height={80} lines={8} birds={3} wind={0} seed={3} color="currentColor"
                style={{ maskImage: "linear-gradient(to right, transparent 35%, #000 60%)" }} />
            </div>
            <div className="relative z-10 rounded-lg border border-workspace-border bg-white/80 dark:bg-slate-900/75 px-2 py-1 text-right backdrop-blur-sm">
              <div className="text-[10px] font-bold tabular-nums text-workspace-ink leading-none">
                20:43
              </div>
              <div className="text-[7px] text-amber-600 dark:text-amber-400 font-medium mt-0.5 leading-none">
                Âm lịch
              </div>
            </div>
          </>
        ) : (
          <div className="relative z-10 rounded-lg border border-workspace-border bg-white dark:bg-slate-900/70 px-2 py-1 text-right">
            <div className="text-[10px] font-bold tabular-nums text-workspace-ink leading-none">
              20:43
            </div>
            <div className="text-[7px] text-slate-400 font-medium mt-0.5 leading-none">
              Tối giản
            </div>
          </div>
        )}
      </div>
    </div>
  );
}