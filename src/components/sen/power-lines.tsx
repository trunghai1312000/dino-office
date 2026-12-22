// PowerLines: the tangle of power lines over a Vietnamese street. Cables sag between poles and sway in the wind, spare coils and meter boxes hang where they always do, and the sparrows on the wire take off when the pointer comes close.
// From SenUI (https://senui.app/components/power-lines/), first published in vnlogos Studio. MIT.
import { useEffect, useMemo, useRef, useState, type CSSProperties } from "react"

function rng(seed: number) {
  let a = (seed * 2654435761) >>> 0
  return () => { a = (a + 0x6d2b79f5) >>> 0; let t = a; t = Math.imul(t ^ (t >>> 15), t | 1); t ^= t + Math.imul(t ^ (t >>> 7), t | 61); return ((t ^ (t >>> 14)) >>> 0) / 4294967296 }
}

type Span = { x0: number; y0: number; x1: number; y1: number; sag: number; w: number; ph: number; sp: number }
const LEVELS = [0.2, 0.31, 0.42]

function layout(seed: number, lines: number, W: number, H: number) {
  const rand = rng(seed)
  const poles = W < 520 ? [W * 0.5] : [W * 0.17, W * 0.8]
  const xs = [-30, ...poles, W + 30]
  const spans: Span[] = []
  let perch = 0
  for (let i = 0; i < lines; i++) {
    const level = LEVELS[i % 3]
    const w = i === 0 ? 2.4 : rand() < 0.18 ? 2.2 : 0.8 + rand() * 0.9
    const ys = xs.map(() => H * (level + (rand() - 0.5) * 0.05))
    for (let s = 0; s < xs.length - 1; s++) {
      const droop = i === 0 ? 0.35 : rand()
      // The first cable, between the poles (or on the wider side of a single pole), is where the birds sit.
      if (i === 0 && s === Math.min(1, xs.length - 2)) perch = spans.length
      spans.push({ x0: xs[s], y0: ys[s], x1: xs[s + 1], y1: ys[s + 1], sag: Math.min(H * 0.5, (xs[s + 1] - xs[s]) * (0.03 + droop * droop * 0.17)), w, ph: rand() * 6.28, sp: 0.5 + rand() * 0.9 })
    }
  }
  return { poles, spans, perch }
}

// Where the control point of a span is at time t (seconds): the cable swings sideways and lifts a little.
const bend = (s: Span, t: number, wind: number) => ({
  cx: (s.x0 + s.x1) / 2 + Math.sin(t * s.sp + s.ph) * wind * (4 + s.sag * 0.12),
  cy: (s.y0 + s.y1) / 2 + 2 * s.sag + Math.cos(t * s.sp * 0.7 + s.ph) * wind * s.sag * 0.05,
})
const path = (s: Span, c: { cx: number; cy: number }) => `M${s.x0.toFixed(1)} ${s.y0.toFixed(1)}Q${c.cx.toFixed(1)} ${c.cy.toFixed(1)} ${s.x1.toFixed(1)} ${s.y1.toFixed(1)}`
const on = (s: Span, c: { cx: number; cy: number }, u: number) => ({ x: (1 - u) ** 2 * s.x0 + 2 * (1 - u) * u * c.cx + u * u * s.x1, y: (1 - u) ** 2 * s.y0 + 2 * (1 - u) * u * c.cy + u * u * s.y1 })

export type PowerLinesProps = {
  /** How many cables. */
  lines?: number
  /** Sparrows on the wire. */
  birds?: number
  /** 0 is a still day, 1 a breeze, 2 before the rain. */
  wind?: number
  /** Height in px. The width follows the container. */
  height?: number
  /** A different seed hangs the cables differently. */
  seed?: number
  /** Defaults to the text colour. */
  color?: string
  className?: string
  style?: CSSProperties
}

export function PowerLines({ lines = 14, birds = 4, wind = 1, height = 220, seed = 3, color = "currentColor", className, style }: PowerLinesProps) {
  const svg = useRef<SVGSVGElement>(null)
  const [W, setW] = useState(1200)
  const H = height
  const plan = useMemo(() => layout(seed, lines, W, H), [seed, lines, W, H])
  const seats = useMemo(() => Array.from({ length: birds }, (_, i) => ({ u: 0.24 + ((i * 0.61803) % 1) * 0.52, flip: i % 3 === 1 })), [birds])

  useEffect(() => {
    const el = svg.current
    if (!el) return
    // Measured at once and on every window resize too: a page opened in a hidden or still-growing
    // window may never get the observer's first report, and the cables would keep the 1200 guess.
    const fit = () => { const w = Math.round(el.getBoundingClientRect().width); if (w) setW(Math.max(200, w)) }
    fit()
    const ro = new ResizeObserver(fit)
    ro.observe(el)
    window.addEventListener("resize", fit)
    return () => { ro.disconnect(); window.removeEventListener("resize", fit) }
  }, [])

  useEffect(() => {
    const el = svg.current
    if (!el) return
    const wires = [...el.querySelectorAll<SVGPathElement>("[data-wire]")]
    const flock = [...el.querySelectorAll<SVGGElement>("[data-bird]")]
    const gone = seats.map(() => -1)
    const mouse = { x: -9999, y: -9999 }
    let raf = 0, seen = true
    const frame = (now: number) => {
      const t = now / 1000
      plan.spans.forEach((s, i) => wires[i]?.setAttribute("d", path(s, bend(s, t, wind))))
      const perch = plan.spans[plan.perch]
      const c = bend(perch, t, wind)
      flock.forEach((b, i) => {
        const p = on(perch, c, seats[i].u)
        if (gone[i] < 0 && Math.hypot(p.x - mouse.x, p.y - mouse.y) < 46) gone[i] = now
        const e = gone[i] < 0 ? -1 : now - gone[i]
        // Off in under a second, away for a few, then back down onto the same spot.
        let dx = 0, dy = 0, o = 1
        if (e >= 0 && e < 900) { dx = e * 0.2 * (seats[i].flip ? -1 : 1); dy = -e * 0.17 - Math.sin(e / 45) * 3; o = 1 - e / 900 }
        else if (e >= 900 && e < 4200) o = 0
        else if (e >= 4200 && e < 4900) { const k = 1 - (e - 4200) / 700; dx = -k * 70 * (seats[i].flip ? -1 : 1); dy = -k * k * 60; o = 1 - k }
        else if (e >= 4900) gone[i] = -1
        b.setAttribute("transform", `translate(${(p.x + dx).toFixed(1)} ${(p.y + dy - perch.w / 2).toFixed(1)}) scale(${seats[i].flip ? -1 : 1} 1)`)
        b.setAttribute("opacity", o.toFixed(2))
      })
      if (seen) raf = requestAnimationFrame(frame)
    }
    frame(0)
    if (matchMedia("(prefers-reduced-motion: reduce)").matches) return
    const move = (e: PointerEvent) => { const r = el.getBoundingClientRect(); mouse.x = e.clientX - r.left; mouse.y = e.clientY - r.top }
    const io = new IntersectionObserver(([e]) => { seen = e.isIntersecting; cancelAnimationFrame(raf); if (seen) raf = requestAnimationFrame(frame) })
    io.observe(el)
    window.addEventListener("pointermove", move, { passive: true })
    return () => { cancelAnimationFrame(raf); io.disconnect(); window.removeEventListener("pointermove", move) }
  }, [plan, seats, wind])

  return (
    <svg ref={svg} aria-hidden="true" className={className} width="100%" height={H} style={{ display: "block", overflow: "hidden", color, ...style }} fill="none" stroke="currentColor" strokeLinecap="round">
      {plan.spans.map((s, i) => <path key={i} data-wire="" strokeWidth={s.w} opacity={s.w > 2 ? 1 : 0.72} d={path(s, bend(s, 0, 0))} />)}
      {plan.poles.map((x, n) => (
        <g key={n} fill="currentColor" stroke="none">
          <rect x={x - 4.5} y={H * 0.1} width={9} height={H} rx={1.5} />
          {LEVELS.map((l) => (
            <g key={l}>
              <rect x={x - 27} y={H * l - 2.5} width={54} height={5} rx={1} />
              {[-22, -9, 9, 22].map((d) => <rect key={d} x={x + d - 2} y={H * l - 9} width={4} height={7} rx={1.5} />)}
            </g>
          ))}
          {/* The spare loops of cable nobody ever takes down, and the row of meters under them. */}
          {n === 0 && [0, 3, 6, 9].map((d) => <ellipse key={d} cx={x - 15 + d * 0.7} cy={H * LEVELS[2] + 19 + d * 0.4} rx={9} ry={13} fill="none" stroke="currentColor" strokeWidth={1.3} />)}
          {n === plan.poles.length - 1 && (
            <g>
              <rect x={x + 6} y={H * 0.54} width={15} height={21} rx={2} />
              <rect x={x - 21} y={H * 0.54} width={15} height={21} rx={2} />
              <rect x={x - 21} y={H * 0.54 + 25} width={15} height={21} rx={2} />
              <path d={`M${x + 13} ${H * 0.54}V${H * LEVELS[2]}M${x - 13} ${H * 0.54}V${H * LEVELS[2]}`} stroke="currentColor" strokeWidth={1.2} fill="none" />
            </g>
          )}
        </g>
      ))}
      {seats.map((_, i) => (
        <g key={i} data-bird="" fill="currentColor" stroke="none">
          <ellipse cx={0} cy={-5} rx={5.4} ry={3.9} />
          <circle cx={4.4} cy={-8.8} r={2.7} />
          <path d="M-3.6-6.4-11.5-3.4-4.4-2.8ZM6.6-9.2 9.4-8.5 6.7-7.8Z" />
        </g>
      ))}
    </svg>
  )
}
