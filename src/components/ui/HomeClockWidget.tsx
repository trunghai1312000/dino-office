import { memo, useEffect, useState } from "react";
import { Calendar, Moon, Sun, Sunset } from "lucide-react";
import { MoonPhase, moonName } from "@/components/sen/moon-phase";
import type { VisualTheme } from "@/store/useAppStore";
import { formatVietnameseClockInfo } from "@/utils/vietnameseCalendar";

function PeriodIcon({
  period,
}: {
  period: "morning" | "noon" | "afternoon" | "evening";
}) {
  if (period === "evening") {
    return <Moon className="w-3.5 h-3.5 text-amber-500 dark:text-amber-300 shrink-0" />;
  }
  if (period === "afternoon") {
    return <Sunset className="w-3.5 h-3.5 text-amber-600 dark:text-amber-300 shrink-0" />;
  }
  return <Sun className="w-3.5 h-3.5 text-amber-600 dark:text-amber-300 shrink-0" />;
}

function msUntilNextMinute(date: Date): number {
  return (60 - date.getSeconds()) * 1000 - date.getMilliseconds() + 50;
}

/**
 * Memoized minute-precision clock widget.
 * Schedules updates strictly at minute boundaries and pauses when `document.hidden` is true.
 */
export const HomeClockWidget = memo(function HomeClockWidget({
  visualTheme,
}: {
  visualTheme: VisualTheme;
}) {
  const [now, setNow] = useState(() => new Date());

  useEffect(() => {
    let timerId: number | null = null;

    const clearTimer = () => {
      if (timerId !== null) {
        window.clearTimeout(timerId);
        timerId = null;
      }
    };

    const scheduleNextTick = () => {
      clearTimer();
      if (document.hidden) return;
      timerId = window.setTimeout(() => {
        const current = new Date();
        setNow(current);
        scheduleNextTick();
      }, msUntilNextMinute(new Date()));
    };

    const handleVisibilityChange = () => {
      if (document.hidden) {
        clearTimer();
      } else {
        setNow(new Date());
        scheduleNextTick();
      }
    };

    scheduleNextTick();
    document.addEventListener("visibilitychange", handleVisibilityChange);
    return () => {
      clearTimer();
      document.removeEventListener("visibilitychange", handleVisibilityChange);
    };
  }, []);

  const info = formatVietnameseClockInfo(now);

  return (
    <div className="vn-clock-card relative z-10 w-full lg:w-auto lg:min-w-[260px] 2xl:min-w-[310px] shrink-0 rounded-2xl border border-workspace-border backdrop-blur-md px-5 py-4 2xl:px-6 2xl:py-5 flex flex-col gap-2 shadow-sm">
      <div className="flex items-center justify-between gap-2">
        <span className="inline-flex items-center gap-1.5 text-xs font-medium text-workspace-muted">
          <PeriodIcon period={info.period} />
          {info.greeting}
        </span>
        {visualTheme === "vn" && (
          <span className="text-[11px] font-semibold px-2 py-0.5 rounded-full bg-amber-50 text-amber-800 dark:text-amber-300 border border-amber-200">
            Việt Nam
          </span>
        )}
      </div>

      <div className="leading-none">
        <span className="text-3xl 2xl:text-[42px] font-bold tracking-tight tabular-nums text-workspace-ink">
          {info.timeText}
        </span>
      </div>

      <div className="pt-2 border-t border-workspace-border flex flex-col gap-1">
        <div className="inline-flex items-center gap-2 text-xs 2xl:text-[13px] font-medium text-workspace-ink">
          <Calendar className="w-3.5 h-3.5 text-workspace-primary shrink-0" />
          <span>{info.solarDateText}</span>
        </div>
        {visualTheme === "vn" && (
          <div className="pt-1 flex items-center gap-2.5">
            <MoonPhase
              day={info.lunar.day}
              size={30}
              caption={false}
              glow={false}
              color="#f5d98e"
              shade="#334155"
              className="shrink-0"
            />
            <div className="min-w-0 leading-snug">
              <div className="text-xs font-medium text-amber-800 dark:text-amber-300 truncate">
                {info.lunarDateText}
              </div>
              <div className="text-[11px] text-workspace-muted">
                {moonName(info.lunar.day)}
              </div>
            </div>
          </div>
        )}
      </div>
    </div>
  );
});
