// Activity Rings: concentric progress rings that sweep to their value with a small overshoot; past the goal a ring laps itself and its tip casts a shadow on the lap below.
// From SenUI (https://senui.app/components/activity-rings/). MIT.
import { useEffect, useRef, useState, type CSSProperties, type ReactNode } from "react"

export type Ring = {
  /** Name of the goal, read aloud and shown in the legend. */
  label: string
  /** How far along it is. */
  value: number
  /** The goal. Past it, the ring goes round again. Defaults to 100. */
  max?: number
  /** One colour, or the colours at the start and at the tip. */
  color?: string | [string, string]
  /** Unit shown after the numbers: "kcal", "min". */
  unit?: string
}

const PALETTE: [string, string][] = [["#ff2f5b", "#ff7a8c"], ["#86e01e", "#c8ff4d"], ["#14c4e8", "#7cf2ff"], ["#ffb020", "#ffe27a"]]

const css = `
@property --sen-ar-p { syntax: "<number>"; inherits: true; initial-value: 0; }
.sen-ar-ring { position: absolute; border-radius: 50%; transition: --sen-ar-p var(--sen-ar-dur) cubic-bezier(.3, 1.5, .5, 1) var(--sen-ar-delay); }
.sen-ar-ring > i { position: absolute; inset: 0; border-radius: 50%; mask: radial-gradient(farthest-side, #0000 calc(100% - var(--sen-ar-w) - .5px), #000 calc(100% - var(--sen-ar-w) + .5px)); }
.sen-ar-cap { position: absolute; left: 50%; top: 0; width: var(--sen-ar-w); height: var(--sen-ar-w); margin-left: calc(var(--sen-ar-w) / -2); border-radius: 50%; }
@media (prefers-reduced-motion: reduce) { .sen-ar-ring { transition: none; } }
`

export type ActivityRingsProps = {
  /** The rings, outermost first. */
  rings: Ring[]
  /** Width and height of the rings in px. */
  size?: number
  /** Thickness of one ring in px. */
  thickness?: number
  /** Space between rings in px. */
  gap?: number
  /** Show the name and numbers of each ring beside it. */
  legend?: boolean
  /** Wait until on screen before the rings fill. */
  inView?: boolean
  /** Multiplies the pace of the sweep. */
  speed?: number
  /** Shown in the middle of the rings. */
  children?: ReactNode
  className?: string
  style?: CSSProperties
}

const fmt = (n: number) => n.toLocaleString("en-US", { maximumFractionDigits: 1 })

export function ActivityRings({ rings, size = 180, thickness = 18, gap = 4, legend = true, inView = true, speed = 1, children, className, style }: ActivityRingsProps) {
  const [on, setOn] = useState(!inView)
  const box = useRef<HTMLDivElement>(null)
  useEffect(() => {
    if (!inView || !box.current) return
    const io = new IntersectionObserver(([e]) => { if (e.isIntersecting) { setOn(true); io.disconnect() } }, { threshold: 0.3 })
    io.observe(box.current)
    return () => io.disconnect()
  }, [inView])

  return (
    <div className={className} style={{ display: "flex", flexWrap: "wrap", alignItems: "center", gap: size * 0.14, ...style }}>
      <style href="sen-activity-rings" precedence="default">{css}</style>
      <div ref={box} style={{ position: "relative", width: size, height: size, flex: "none" }}>
        {rings.map((r, i) => {
          const max = r.max ?? 100, p = max > 0 ? Math.max(0, r.value / max) : 0
          const [a, b] = Array.isArray(r.color) ? r.color : r.color ? [r.color, r.color] : PALETTE[i % PALETTE.length]
          const inset = i * (thickness + gap)
          return (
            <div key={i} className="sen-ar-ring" role="progressbar" aria-label={r.label} aria-valuemin={0} aria-valuemax={max} aria-valuenow={r.value}
              aria-valuetext={`${fmt(r.value)} of ${fmt(max)}${r.unit ? " " + r.unit : ""}`}
              style={{ inset, "--sen-ar-p": on ? p : 0, "--sen-ar-w": `${thickness}px`, "--sen-ar-dur": `${(1.3 + 0.25 * Math.min(p, 2)) / speed}s`, "--sen-ar-delay": `${(i * 0.12) / speed}s` } as CSSProperties}>
              {/* The empty track, then the fill: a sweep from the start colour to the tip colour. */}
              <i aria-hidden="true" style={{ background: `color-mix(in srgb, ${a} 20%, transparent)` }} />
              <i aria-hidden="true" style={{ background: `conic-gradient(${a}, ${b} calc(min(var(--sen-ar-p), 1) * 1turn), #0000 0)` }} />
              <span aria-hidden="true" className="sen-ar-cap" style={{ background: a, opacity: "calc(var(--sen-ar-p) * 60)" }} />
              {/* The tip rides the end of the fill. Near a full lap it starts to cast a shadow forward, onto the lap it covers. */}
              <span aria-hidden="true" style={{ position: "absolute", inset: 0, transform: "rotate(calc(var(--sen-ar-p) * 1turn))" }}>
                <span className="sen-ar-cap" style={{ background: b, opacity: "calc(var(--sen-ar-p) * 60)", boxShadow: `${thickness * 0.16}px 0 ${thickness * 0.3}px rgb(0 0 0 / calc(clamp(0, (var(--sen-ar-p) - .9) * 5, .45)))` }} />
              </span>
            </div>
          )
        })}
        {children !== undefined && <div style={{ position: "absolute", inset: 0, display: "grid", placeItems: "center", textAlign: "center" }}>{children}</div>}
      </div>
      {legend && (
        <ul aria-hidden="true" style={{ listStyle: "none", margin: 0, padding: 0, display: "grid", gap: 10 }}>
          {rings.map((r, i) => {
            const c = Array.isArray(r.color) ? r.color[1] : r.color ?? PALETTE[i % PALETTE.length][1]
            return (
              <li key={i} style={{ lineHeight: 1.2 }}>
                <div style={{ fontSize: ".72em", letterSpacing: ".08em", textTransform: "uppercase", opacity: 0.6 }}>{r.label}</div>
                <div style={{ fontSize: "1.3em", fontWeight: 650, color: c, fontVariantNumeric: "tabular-nums" }}>
                  {fmt(r.value)}<span style={{ opacity: 0.55 }}>/{fmt(r.max ?? 100)}</span>{r.unit && <span style={{ fontSize: ".6em", fontWeight: 600, marginLeft: ".3em", opacity: 0.8 }}>{r.unit.toUpperCase()}</span>}
                </div>
              </li>
            )
          })}
        </ul>
      )}
    </div>
  )
}
