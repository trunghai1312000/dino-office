// MoonPhase: the moon as it looks on a given day of the lunar month, from the thin crescent of the first days through the full moon of rằm to the last sliver. The lit part is one path whose inner edge is half an ellipse, and its Vietnamese name sits underneath.
// From SenUI (https://senui.app/components/moon-phase/), first published in vnlogos Studio. MIT.
import { useEffect, useId, useRef, useState, type CSSProperties } from "react"

/** What people call the moon on a day of the lunar month (1 to 30). */
export function moonName(day: number) {
  if (day === 15) return "Rằm"
  if (day <= 6) return "Trăng non"
  if (day <= 8) return "Thượng huyền"
  if (day <= 13) return "Trăng tròn dần"
  if (day <= 16) return "Trăng tròn"
  if (day <= 21) return "Trăng khuyết dần"
  if (day <= 23) return "Hạ huyền"
  return "Trăng tàn"
}
/** How far through its cycle the moon is on a lunar day: 0 is new, 0.5 is full (the 15th), 1 is new again. */
export const moonPhase = (day: number) => Math.min(1, Math.max(0, (day - 1) / 28))
/** The lit part of a moon of radius r centred on 0,0 as an SVG path. The outer edge is half the disc, the terminator half an ellipse. */
export function moonPath(phase: number, r: number) {
  const waxing = phase <= 0.5, k = Math.cos(phase * 2 * Math.PI)
  // k runs from 1 (new) through 0 (a half moon) to -1 (full): it is how wide the terminator's ellipse is and which way it bulges.
  const rx = (Math.abs(k) * r).toFixed(2), bulge = k > 0 === waxing ? 0 : 1
  return `M0 ${-r}A${r} ${r} 0 0 ${waxing ? 1 : 0} 0 ${r}A${rx} ${r} 0 0 ${bulge} 0 ${-r}Z`
}

export type MoonPhaseProps = {
  /** Day of the lunar month, 1 to 30. 15 is rằm. */
  day: number
  /** Diameter of the moon in px. */
  size?: number
  /** Colour of the lit part. */
  color?: string
  /** Colour of the part in shadow. */
  shade?: string
  /** Show the name and the lunar day under the moon. */
  caption?: boolean
  /** Soft light around the moon, strongest when it is full. */
  glow?: boolean
  className?: string
  style?: CSSProperties
}

export function MoonPhase({ day, size = 160, color = "#f6eccd", shade = "#2a2d3a", caption = true, glow = true, className, style }: MoonPhaseProps) {
  const id = `sen-trang-ram-${useId().replace(/[^a-z0-9]/gi, "")}`
  const goal = moonPhase(day)
  const [phase, setPhase] = useState(goal)
  const from = useRef(goal)
  // The terminator sweeps across to the new day instead of jumping.
  useEffect(() => {
    const start = from.current
    if (start === goal) return
    if (matchMedia("(prefers-reduced-motion: reduce)").matches) { from.current = goal; setPhase(goal); return }
    let raf = 0
    const t0 = performance.now(), ms = 300 + Math.abs(goal - start) * 900
    const step = (now: number) => {
      const u = Math.min(1, (now - t0) / ms), e = 1 - (1 - u) ** 3
      from.current = start + (goal - start) * e
      setPhase(from.current)
      if (u < 1) raf = requestAnimationFrame(step)
    }
    raf = requestAnimationFrame(step)
    return () => cancelAnimationFrame(raf)
  }, [goal])

  const lit = (1 - Math.cos(phase * 2 * Math.PI)) / 2
  return (
    <div className={className} style={{ display: "inline-flex", flexDirection: "column", alignItems: "center", gap: size * 0.09, fontFamily: "system-ui, sans-serif", ...style }}>
      <svg width={size} height={size} viewBox="-52 -52 104 104" role="img" aria-label={`${moonName(day)}, ngày ${day} âm lịch`}
        style={{ display: "block", overflow: "visible", filter: glow ? `drop-shadow(0 0 ${(size * 0.12 * lit + 0.01).toFixed(2)}px color-mix(in srgb, ${color} ${Math.round(lit * 70)}%, transparent))` : undefined }}>
        <defs><clipPath id={id}><path d={moonPath(phase, 50)} /></clipPath></defs>
        <circle r="50" fill={shade} />
        <g clipPath={`url(#${id})`}>
          <circle r="50" fill={color} />
          {/* The seas: the grey patches people see chú Cuội and his banyan tree in. */}
          <g fill="#000" fillOpacity="0.11">
            <ellipse cx="-17" cy="-19" rx="15" ry="12" transform="rotate(-24 -17 -19)" />
            <ellipse cx="9" cy="-25" rx="10" ry="8" />
            <ellipse cx="20" cy="-6" rx="9" ry="12" transform="rotate(18 20 -6)" />
            <ellipse cx="-22" cy="9" rx="11" ry="16" transform="rotate(14 -22 9)" />
            <ellipse cx="4" cy="3" rx="6" ry="5" />
            <circle cx="12" cy="31" r="4.5" />
          </g>
        </g>
        <circle r="50" fill="none" stroke={color} strokeOpacity="0.16" />
      </svg>
      {caption && (
        <div style={{ textAlign: "center", lineHeight: 1.25 }}>
          <div style={{ fontSize: Math.max(12, size * 0.115), fontWeight: 700 }}>{moonName(day)}</div>
          <div style={{ fontSize: Math.max(10, size * 0.075), opacity: 0.62 }}>{day <= 10 ? `mùng ${day}` : `ngày ${day}`} âm lịch</div>
        </div>
      )}
    </div>
  )
}
