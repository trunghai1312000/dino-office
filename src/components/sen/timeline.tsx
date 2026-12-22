// Timeline: a vertical timeline whose line draws itself down as you scroll, lighting each point it reaches and bringing its entry into view.
// From SenUI (https://senui.app/components/timeline/). MIT.
import { useEffect, useRef, useState, type CSSProperties, type ReactNode, type RefObject } from "react"

const css = `
.sen-tline{position:relative;padding-left:34px}
.sen-tline-list{margin:0;padding:0;list-style:none}
.sen-tline-track,.sen-tline-fill{position:absolute;left:10px;top:0;width:2px;translate:-50% 0;border-radius:2px}
.sen-tline-track{bottom:0;background:color-mix(in srgb,currentColor 12%,transparent)}
.sen-tline-fill{background:linear-gradient(transparent,var(--sen-tline-c) 72px)}
.sen-tline-fill::after{content:"";position:absolute;left:50%;bottom:-4px;width:8px;height:8px;translate:-50% 0;border-radius:50%;background:var(--sen-tline-c);box-shadow:0 0 0 4px color-mix(in srgb,var(--sen-tline-c) 24%,transparent),0 0 18px var(--sen-tline-c)}
.sen-tline[data-still] .sen-tline-fill::after{display:none}
.sen-tline-item{position:relative;padding-bottom:34px}
.sen-tline-item:last-child{padding-bottom:0}
.sen-tline-dot{position:absolute;left:-24px;top:5px;width:8px;height:8px;translate:-50% 0;border-radius:50%;background:color-mix(in srgb,currentColor 30%,transparent);transition:scale var(--sen-tline-t) cubic-bezier(.3,1.6,.5,1),background-color var(--sen-tline-t),box-shadow var(--sen-tline-t)}
.sen-tline-item[data-on] .sen-tline-dot{scale:1.5;background:var(--sen-tline-c);box-shadow:0 0 0 3px color-mix(in srgb,var(--sen-tline-c) 22%,transparent)}
.sen-tline-body{opacity:0;translate:0 14px;filter:blur(4px);transition:opacity var(--sen-tline-t),translate var(--sen-tline-t) cubic-bezier(.2,.8,.2,1),filter var(--sen-tline-t)}
.sen-tline-item[data-on] .sen-tline-body{opacity:1;translate:0;filter:none}
.sen-tline-date{display:block;margin-bottom:3px;font-size:.8em;font-weight:500;letter-spacing:.02em;opacity:.6;font-variant-numeric:tabular-nums}
.sen-tline-title{display:block;font-size:1.06em;font-weight:650;line-height:1.3}
.sen-tline-text{margin-top:5px;font-size:.92em;line-height:1.6;opacity:.75}
@media (prefers-reduced-motion:reduce){.sen-tline-dot,.sen-tline-body{transition:none}}
`

export type TimelineItem = {
  /** The heading of the entry. */
  title: ReactNode
  /** A date or step above the heading. */
  date?: ReactNode
  /** The text under the heading. */
  content?: ReactNode
}

export type TimelineProps = {
  /** The entries, first at the top. */
  items: TimelineItem[]
  /** The element that scrolls, when it is not the page. */
  root?: RefObject<HTMLElement | null>
  /** Where the line's tip sits, as a share of the scrolling area's height from its top. */
  anchor?: number
  /** Colour of the drawn line and the points it has reached. */
  color?: string
  /** Entries stay shown once reached, even when you scroll back up. */
  once?: boolean
  /** Multiplies the speed of each entry's reveal. */
  speed?: number
  className?: string
  style?: CSSProperties
}

export function Timeline({ items, root, anchor = 0.6, color = "#e0a526", once = true, speed = 1, className, style }: TimelineProps) {
  const list = useRef<HTMLDivElement>(null)
  const [fill, setFill] = useState(0)
  const [reached, setReached] = useState(-1)
  const [still, setStill] = useState(false)

  useEffect(() => {
    const el = list.current
    if (!el) return
    // Under reduced motion the whole line is drawn and every entry shows.
    if (matchMedia("(prefers-reduced-motion: reduce)").matches) { setStill(true); return }
    const scroller: HTMLElement | Window = root?.current ?? window
    let frame = 0
    const measure = () => {
      frame = 0
      const r = el.getBoundingClientRect()
      const view = root?.current ? root.current.getBoundingClientRect() : { top: 0, height: innerHeight }
      const tip = Math.max(0, Math.min(r.height, view.top + view.height * anchor - r.top))
      let k = -1
      el.querySelectorAll(".sen-tline-dot").forEach((d, i) => { if (d.getBoundingClientRect().top + 4 - r.top <= tip) k = i })
      setFill(tip)
      setReached((p) => (once ? Math.max(p, k) : k))
    }
    // One measurement per frame at most, and only when something scrolled or changed size.
    const ask = () => { if (!frame) frame = requestAnimationFrame(measure) }
    ask()
    scroller.addEventListener("scroll", ask, { passive: true })
    addEventListener("resize", ask)
    const ro = new ResizeObserver(ask)
    ro.observe(el)
    return () => { cancelAnimationFrame(frame); scroller.removeEventListener("scroll", ask); removeEventListener("resize", ask); ro.disconnect() }
  }, [root, anchor, once])

  return (
    <div ref={list} className={`sen-tline ${className ?? ""}`} data-still={still || undefined}
      style={{ "--sen-tline-c": color, "--sen-tline-t": `${650 / speed}ms`, ...style } as CSSProperties}>
      <style href="sen-timeline" precedence="default">{css}</style>
      <span className="sen-tline-track" aria-hidden="true" />
      <span className="sen-tline-fill" aria-hidden="true" style={{ height: still ? "100%" : fill }} />
      <ol className="sen-tline-list">
        {items.map((it, i) => (
          <li key={i} className="sen-tline-item" data-on={still || i <= reached || undefined}>
            <span className="sen-tline-dot" aria-hidden="true" />
            <div className="sen-tline-body">
              {it.date != null && <span className="sen-tline-date">{it.date}</span>}
              <span className="sen-tline-title">{it.title}</span>
              {it.content != null && <div className="sen-tline-text">{it.content}</div>}
            </div>
          </li>
        ))}
      </ol>
    </div>
  )
}
