// BronzeDrum: the face of a bronze drum. A star at the centre and rings of saw-teeth, circles joined by tangents, flying birds and short strokes, each ring turning slowly against the next. Use it small as a loader or large as a backdrop.
// From SenUI (https://senui.app/components/bronze-drum/), first published in vnlogos Studio. MIT.
import type { CSSProperties, ReactNode } from "react"

const css = `
.sen-trongdong-turn { transform-box: view-box; transform-origin: 0 0; animation: sen-trongdong-spin var(--sen-t) linear infinite; }
@keyframes sen-trongdong-spin { to { transform: rotate(360deg); } }
@media (prefers-reduced-motion: reduce) { .sen-trongdong-turn { animation: none; } }
`

const f = (n: number) => n.toFixed(2)
const polar = (r: number, deg: number) => { const a = ((deg - 90) * Math.PI) / 180; return [r * Math.cos(a), r * Math.sin(a)] }
// The same mark repeated n times around the centre. The mark is drawn at the top of the ring.
const around = (n: number, mark: ReactNode) => Array.from({ length: n }, (_, i) => <g key={i} transform={`rotate(${f((i * 360) / n)})`}>{mark}</g>)

/** The points of an n-rayed star, for a `<polygon>`. */
export function starPoints(rays: number, outer: number, inner: number): string {
  return Array.from({ length: rays * 2 }, (_, i) => polar(i % 2 ? inner : outer, (i * 180) / rays).map(f).join(",")).join(" ")
}

export type BronzeDrumProps = {
  /** Width and height in px. */
  size?: number
  /** Defaults to the text colour, like a rubbing of the drum. */
  color?: string
  /** Rays of the star. Drums have 8 to 16; the best known has 14. */
  rays?: number
  /** Birds in the flying ring. */
  birds?: number
  /** Seconds for the slowest ring to go round once. */
  speed?: number
  /** Turn the rings. Off shows the drum still. */
  spin?: boolean
  /** What a screen reader says. Pass "Đang tải" when it is a loader. */
  ariaLabel?: string
  className?: string
  style?: CSSProperties
}

export function BronzeDrum({ size = 220, color = "currentColor", rays = 14, birds = 8, speed = 48, spin = true, ariaLabel = "Mặt trống đồng", className, style }: BronzeDrumProps) {
  // Each ring has its own pace and every other one goes the other way.
  const turn = (i: number, pace: number): { className?: string; style?: CSSProperties } =>
    spin ? { className: "sen-trongdong-turn", style: { "--sen-t": `${f(speed * pace)}s`, animationDirection: i % 2 ? "reverse" : "normal" } as CSSProperties } : {}
  const line = (r: number, w = 0.6) => <circle key={r} r={r} fill="none" stroke={color} strokeWidth={w} />
  // Circles with a dot, each joined to the next by a slanting tangent: the commonest border on the drums.
  const tangents = (r: number, n: number, c: number) => Array.from({ length: n }, (_, i) => {
    const a = (i * 360) / n, b = ((i + 1) * 360) / n, [x, y] = polar(r, a), [nx, ny] = polar(r, b)
    const [ox, oy] = polar(c, a + 45), [ix, iy] = polar(c, b + 225)
    return (
      <g key={i}>
        <circle cx={f(x)} cy={f(y)} r={c} fill="none" stroke={color} strokeWidth=".55" />
        <circle cx={f(x)} cy={f(y)} r={c * 0.28} fill={color} />
        <line x1={f(x + ox)} y1={f(y + oy)} x2={f(nx + ix)} y2={f(ny + iy)} stroke={color} strokeWidth=".55" />
      </g>
    )
  })
  const teeth = (r: number, to: number, n: number) => { const w = (Math.PI * r) / n; return around(n, <polygon points={`${f(-w)},${-r} ${f(w)},${-r} 0,${-to}`} fill={color} />) }
  return (
    <span role="img" aria-label={ariaLabel} className={className} style={{ display: "inline-block", width: size, height: size, lineHeight: 0, verticalAlign: "middle", ...style }}>
      <style href="sen-trongdong" precedence="default">{css}</style>
      <svg aria-hidden="true" width="100%" height="100%" viewBox="-100 -100 200 200" style={{ display: "block", overflow: "visible" }}>
      {[27, 28.6, 35, 43, 44.4, 52, 69, 70.4, 79, 87, 94.5].map((r) => line(r))}
      {line(98, 1.6)}
      <g {...turn(0, 1)}>
        <polygon points={starPoints(rays, 25.5, 8.5)} fill={color} />
        {/* Between the rays: nested chevrons, a short form of the feathered motif cast there. */}
        {around(rays, <path transform={`rotate(${f(180 / rays)})`} d="M-2.6 -24.5L0 -20.5L2.6 -24.5M-1.7 -20.5L0 -17.5L1.7 -20.5M-.9 -16.6L0 -14.8L.9 -16.6" fill="none" stroke={color} strokeWidth=".55" />)}
      </g>
      <g {...turn(1, 0.7)}>{around(40, <circle cy="-31.8" r=".95" fill={color} />)}{tangents(39, 22, 2.3)}</g>
      <g {...turn(2, 0.85)}>{teeth(45, 51, 44)}</g>
      {/* The birds fly anticlockwise: long beak, crest, swept wings and a forked tail, a few strokes each. */}
      <g {...turn(3, 0.55)}>
        {around(birds, <path d="M-14 -61.4L-6.5 -60H5M-6.5 -60L-4 -64M-1 -60L4.5 -66.2M-1 -60L4.5 -53.8M5 -60L10 -62.2M5 -60L10 -57.8" fill="none" stroke={color} strokeWidth="1.15" strokeLinecap="round" strokeLinejoin="round" />)}
        {around(birds, <circle transform={`rotate(${f(180 / birds)})`} cy="-60" r="1.3" fill={color} />)}
      </g>
      <g {...turn(4, 0.9)}>{tangents(74.7, 40, 2.4)}</g>
      <g {...turn(5, 1)}>{teeth(80, 86, 72)}{around(96, <line y1="-88.6" y2="-93" stroke={color} strokeWidth=".7" />)}</g>
      </svg>
    </span>
  )
}
