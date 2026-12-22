/**
 * Pure TypeScript Ink drawing engine for VN-Office DOCX Draw tab.
 * 100% offline, zero external dependencies.
 */

export type InkTool = "select" | "pen" | "highlighter" | "eraser";

export interface InkPoint {
  x: number;
  y: number;
}

export interface InkStroke {
  id: string;
  kind: "pen" | "highlighter";
  color: string;
  width: number;
  points: InkPoint[];
}

export const INK_PEN_COLORS: Array<{ hex: string; label: string }> = [
  { hex: "#0F172A", label: "Đen" },
  { hex: "#2563EB", label: "Xanh dương" },
  { hex: "#DC2626", label: "Đỏ" },
  { hex: "#16A34A", label: "Xanh lá" },
  { hex: "#7C3AED", label: "Tím" },
];

export const INK_HIGHLIGHTER_COLORS: Array<{ hex: string; label: string }> = [
  { hex: "#FACC15", label: "Vàng" },
  { hex: "#4ADE80", label: "Xanh lá" },
  { hex: "#FB7185", label: "Hồng" },
  { hex: "#38BDF8", label: "Xanh trời" },
];

export const INK_WIDTH_PRESETS: Array<{ width: number; label: string }> = [
  { width: 2, label: "2px" },
  { width: 4, label: "4px" },
  { width: 8, label: "8px" },
  { width: 14, label: "14px" },
];

let inkSeq = 0;
export function nextInkId(): string {
  inkSeq += 1;
  return `ink-${Date.now().toString(36)}-${inkSeq}`;
}

/** Drop points closer than `minDist` to keep SVG paths light on 8-16GB machines. */
export function simplifyStrokePoints(
  points: InkPoint[],
  minDist = 1.5
): InkPoint[] {
  if (points.length <= 2) return points;
  const out: InkPoint[] = [points[0]!];
  const minSq = minDist * minDist;
  for (let i = 1; i < points.length - 1; i++) {
    const prev = out[out.length - 1]!;
    const cur = points[i]!;
    const dx = cur.x - prev.x;
    const dy = cur.y - prev.y;
    if (dx * dx + dy * dy >= minSq) out.push(cur);
  }
  out.push(points[points.length - 1]!);
  return out;
}

/** Smooth SVG path data using quadratic Bézier curves through midpoints. */
export function strokePathD(points: InkPoint[]): string {
  if (points.length === 0) return "";
  const p0 = points[0]!;
  if (points.length === 1) {
    return `M ${p0.x.toFixed(1)} ${p0.y.toFixed(1)} L ${(p0.x + 0.1).toFixed(1)} ${(p0.y + 0.1).toFixed(1)}`;
  }
  if (points.length === 2) {
    const p1 = points[1]!;
    return `M ${p0.x.toFixed(1)} ${p0.y.toFixed(1)} L ${p1.x.toFixed(1)} ${p1.y.toFixed(1)}`;
  }
  let d = `M ${p0.x.toFixed(1)} ${p0.y.toFixed(1)}`;
  for (let i = 1; i < points.length - 1; i++) {
    const cur = points[i]!;
    const next = points[i + 1]!;
    const mx = (cur.x + next.x) / 2;
    const my = (cur.y + next.y) / 2;
    d += ` Q ${cur.x.toFixed(1)} ${cur.y.toFixed(1)} ${mx.toFixed(1)} ${my.toFixed(1)}`;
  }
  const last = points[points.length - 1]!;
  d += ` L ${last.x.toFixed(1)} ${last.y.toFixed(1)}`;
  return d;
}

function pointToSegmentDistSq(
  px: number,
  py: number,
  ax: number,
  ay: number,
  bx: number,
  by: number
): number {
  const vx = bx - ax;
  const vy = by - ay;
  const lenSq = vx * vx + vy * vy;
  if (lenSq === 0) {
    const dx = px - ax;
    const dy = py - ay;
    return dx * dx + dy * dy;
  }
  const t = Math.max(0, Math.min(1, ((px - ax) * vx + (py - ay) * vy) / lenSq));
  const cx = ax + t * vx;
  const cy = ay + t * vy;
  const dx = px - cx;
  const dy = py - cy;
  return dx * dx + dy * dy;
}

/** Hit-test eraser point against a stroke's polyline segments. */
export function strokeHitTest(
  stroke: InkStroke,
  pt: InkPoint,
  radius = 8
): boolean {
  const pts = stroke.points;
  if (pts.length === 0) return false;
  const threshold = radius + stroke.width / 2;
  const threshSq = threshold * threshold;
  if (pts.length === 1) {
    const dx = pt.x - pts[0]!.x;
    const dy = pt.y - pts[0]!.y;
    return dx * dx + dy * dy <= threshSq;
  }
  for (let i = 0; i < pts.length - 1; i++) {
    const a = pts[i]!;
    const b = pts[i + 1]!;
    if (pointToSegmentDistSq(pt.x, pt.y, a.x, a.y, b.x, b.y) <= threshSq) {
      return true;
    }
  }
  return false;
}
