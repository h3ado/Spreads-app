/**
 * Outlines of the preset shapes, as SVG path data in a w x h box (pixels).
 * The same paths draw shapes on screen (SVG), on the canvas (Path2D) and in
 * print. Adjustments use Excel's units (1/100000 of the shorter side, or of
 * the width/height as each preset defines), so imported shapes keep their look.
 * Pure.
 */
import type { ArrowHead, ShapeSpec } from './model'

const f = (n: number) => (Math.round(n * 100) / 100).toString()
const pt = (x: number, y: number) => `${f(x)} ${f(y)}`

export interface ShapeGeometry {
  /** Outline (closed for areas, open for lines). */
  path: string
  /** The path is a line: never filled. */
  open: boolean
  /** Where text goes inside the shape, relative to the box. */
  textBox: { x: number; y: number; width: number; height: number }
  /** End points of an open path, with the direction it leaves each end (for arrow heads). */
  ends?: { head: { x: number; y: number; dx: number; dy: number }; tail: { x: number; y: number; dx: number; dy: number } }
}

function adj(spec: Pick<ShapeSpec, 'adjust'>, key: string, fallback: number): number {
  const value = spec.adjust?.[key]
  return typeof value === 'number' && Number.isFinite(value) ? value : fallback
}

export function shapeGeometry(spec: Pick<ShapeSpec, 'kind' | 'adjust'>, w: number, h: number): ShapeGeometry {
  const ss = Math.min(w, h)
  const full = { x: 0, y: 0, width: w, height: h }
  switch (spec.kind) {
    case 'roundRect': {
      const r = Math.min(ss / 2, (ss * adj(spec, 'adj', 16667)) / 100000)
      const k = r * 0.4477
      return {
        path: `M${pt(r, 0)}H${f(w - r)}C${pt(w - k, 0)} ${pt(w, k)} ${pt(w, r)}V${f(h - r)}C${pt(w, h - k)} ${pt(w - k, h)} ${pt(w - r, h)}H${f(r)}C${pt(k, h)} ${pt(0, h - k)} ${pt(0, h - r)}V${f(r)}C${pt(0, k)} ${pt(k, 0)} ${pt(r, 0)}Z`,
        open: false,
        textBox: { x: r * 0.29, y: r * 0.29, width: w - r * 0.58, height: h - r * 0.58 },
      }
    }
    case 'ellipse': {
      const rx = w / 2
      const ry = h / 2
      return {
        path: `M${pt(0, ry)}A${f(rx)} ${f(ry)} 0 1 1 ${pt(w, ry)}A${f(rx)} ${f(ry)} 0 1 1 ${pt(0, ry)}Z`,
        open: false,
        textBox: { x: w * 0.146, y: h * 0.146, width: w * 0.708, height: h * 0.708 },
      }
    }
    case 'triangle': {
      const apex = (w * adj(spec, 'adj', 50000)) / 100000
      return { path: `M${pt(apex, 0)}L${pt(w, h)}L${pt(0, h)}Z`, open: false, textBox: { x: w / 4, y: h / 2, width: w / 2, height: h / 2 } }
    }
    case 'rightArrow': {
      const shaft = (h * adj(spec, 'adj1', 50000)) / 100000
      const head = Math.min(w, (ss * adj(spec, 'adj2', 50000)) / 100000)
      const y1 = (h - shaft) / 2
      const y2 = y1 + shaft
      const x = w - head
      return {
        path: `M${pt(0, y1)}L${pt(x, y1)}L${pt(x, 0)}L${pt(w, h / 2)}L${pt(x, h)}L${pt(x, y2)}L${pt(0, y2)}Z`,
        open: false,
        textBox: { x: 0, y: y1, width: x + (head * (y1 / (h / 2 || 1))), height: shaft },
      }
    }
    case 'callout': {
      // Excel's wedgeRectCallout: the tail tip is an offset from the centre in 1/100000 of the box.
      const tx = w / 2 + (w * adj(spec, 'adj1', -20833)) / 100000
      const ty = h / 2 + (h * adj(spec, 'adj2', 62500)) / 100000
      const below = ty > h
      const above = ty < 0
      const right = tx > w
      const left = tx < 0
      let p: string
      if (below || (!above && !left && !right)) {
        p = `M0 0H${f(w)}V${f(h)}H${f(w * 7 / 12)}L${pt(tx, ty)}L${pt(w * 5 / 12, h)}H0Z`
      } else if (above) {
        p = `M0 0H${f(w * 5 / 12)}L${pt(tx, ty)}L${pt(w * 7 / 12, 0)}H${f(w)}V${f(h)}H0Z`
      } else if (right) {
        p = `M0 0H${f(w)}V${f(h * 5 / 12)}L${pt(tx, ty)}L${pt(w, h * 7 / 12)}V${f(h)}H0Z`
      } else {
        p = `M0 0H${f(w)}V${f(h)}H0V${f(h * 7 / 12)}L${pt(tx, ty)}L${pt(0, h * 5 / 12)}Z`
      }
      return { path: p, open: false, textBox: full }
    }
    case 'star5': {
      const cx = w / 2
      const cy = h / 2
      const inner = adj(spec, 'adj', 19098) / 50000
      const points: string[] = []
      for (let i = 0; i < 10; i++) {
        const angle = -Math.PI / 2 + (i * Math.PI) / 5
        const r = i % 2 === 0 ? 1 : inner
        points.push(pt(cx + Math.cos(angle) * (w / 2) * r, cy + Math.sin(angle) * (h / 2) * r * 1.05 + h * 0.025))
      }
      return { path: `M${points.join('L')}Z`, open: false, textBox: { x: w * 0.3, y: h * 0.38, width: w * 0.4, height: h * 0.4 } }
    }
    case 'line':
    case 'arrow':
      return {
        path: `M0 0L${pt(w, h)}`,
        open: true,
        textBox: full,
        ends: { head: { x: 0, y: 0, dx: -w, dy: -h }, tail: { x: w, y: h, dx: w, dy: h } },
      }
    case 'elbow': {
      const mid = (w * adj(spec, 'adj1', 50000)) / 100000
      return {
        path: `M0 0H${f(mid)}V${f(h)}H${f(w)}`,
        open: true,
        textBox: full,
        ends: { head: { x: 0, y: 0, dx: -1, dy: 0 }, tail: { x: w, y: h, dx: 1, dy: 0 } },
      }
    }
    default:
      return { path: `M0 0H${f(w)}V${f(h)}H0Z`, open: false, textBox: full }
  }
}

/** An arrow head at a line end pointing along (dx, dy), as a closed or open path. Sizes follow Excel's "medium". */
export function arrowHeadPath(type: ArrowHead, end: { x: number; y: number; dx: number; dy: number }, lineWidthPx: number): { path: string; filled: boolean } | null {
  if (type === 'none') return null
  const length = Math.hypot(end.dx, end.dy) || 1
  const ux = end.dx / length
  const uy = end.dy / length
  const size = Math.max(6, lineWidthPx * 3.5)
  const back = { x: end.x - ux * size, y: end.y - uy * size }
  const nx = -uy * size * 0.5
  const ny = ux * size * 0.5
  if (type === 'oval') {
    const r = size * 0.4
    return { path: `M${pt(end.x - r, end.y)}A${f(r)} ${f(r)} 0 1 1 ${pt(end.x + r, end.y)}A${f(r)} ${f(r)} 0 1 1 ${pt(end.x - r, end.y)}Z`, filled: true }
  }
  if (type === 'arrow') return { path: `M${pt(back.x + nx, back.y + ny)}L${pt(end.x, end.y)}L${pt(back.x - nx, back.y - ny)}`, filled: false }
  return { path: `M${pt(end.x, end.y)}L${pt(back.x + nx, back.y + ny)}L${pt(back.x - nx, back.y - ny)}Z`, filled: true }
}

/** SVG stroke-dasharray for a dash style, scaled by the line width (px). */
export function dashArray(dash: ShapeSpec['dash'], widthPx: number): string | null {
  const w = Math.max(1, widthPx)
  switch (dash) {
    case 'dash': return `${f(w * 4)} ${f(w * 3)}`
    case 'dot': return `${f(w)} ${f(w)}`
    case 'dashDot': return `${f(w * 4)} ${f(w * 3)} ${f(w)} ${f(w * 3)}`
    case 'longDash': return `${f(w * 8)} ${f(w * 3)}`
    default: return null
  }
}

/** Points to pixels. */
export const PX_PER_PT = 4 / 3
