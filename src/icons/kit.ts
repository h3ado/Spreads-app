/**
 * The icon kit's core: icons are plain data (a list of SVG shapes whose colours are palette
 * letters), turned into React elements (createElement, no JSX) or DOM nodes by the renderers
 * below, plus the reusable building blocks the icons are assembled from.
 *
 * Two grids, drawn separately: 16 × 16 (small and icon-only buttons, file bar, menus) and
 * 32 × 32 (large ribbon buttons). One-pixel outlines sit on the half-pixel grid (x.5) so they stay
 * crisp at 1× and 2×. Colours come from src/icons/icons.css (--ico-*), so every theme, Coloured
 * icons off and Stealth work without changing the drawings.
 */

/** Palette letters: Line, inK (a line drawn on paper), Paper, Shade, On-accent, accents, Soft tints, and C = the live colour (font/fill colour bar). */
export type Paint = 'L' | 'K' | 'P' | 'S' | 'W' | 'g' | 'b' | 'r' | 'a' | 'p' | 't' | 'o' | 'G' | 'B' | 'A' | 'C' | 'none'

const PAINT: Record<Exclude<Paint, 'C' | 'none'>, string> = {
  L: 'var(--ico-line)',
  K: 'var(--ico-ink, var(--ico-line))',
  P: 'var(--ico-paper)',
  S: 'var(--ico-shade)',
  W: 'var(--ico-on)',
  g: 'var(--ico-green)',
  b: 'var(--ico-blue)',
  r: 'var(--ico-red)',
  a: 'var(--ico-amber)',
  p: 'var(--ico-purple)',
  t: 'var(--ico-teal)',
  o: 'var(--ico-orange)',
  G: 'var(--ico-green-soft)',
  B: 'var(--ico-blue-soft)',
  A: 'var(--ico-amber-soft)',
}

type Attrs = Record<string, string | number>
/** One SVG shape: tag, attributes in React spelling (strokeWidth), children for groups. */
export type Shape = [tag: string, attrs: Attrs, children?: Shape[]]
export interface IconArt {
  /** 16 × 16 drawing. */
  s: Shape[]
  /** 32 × 32 drawing (large ribbon buttons); the 16 one is scaled when there is none. */
  l?: Shape[]
}

// ------------------------------------------------------------------ primitives

/** A path; fill and stroke are palette letters ('none' for neither). */
export const path = (d: string, fill: Paint = 'none', stroke: Paint = 'L', extra: Attrs = {}): Shape => ['path', { d, fill, stroke, ...extra }]
export const rect = (x: number, y: number, w: number, h: number, fill: Paint = 'P', stroke: Paint = 'L', extra: Attrs = {}): Shape => ['rect', { x, y, width: w, height: h, fill, stroke, ...extra }]
export const circle = (cx: number, cy: number, r: number, fill: Paint = 'P', stroke: Paint = 'L', extra: Attrs = {}): Shape => ['circle', { cx, cy, r, fill, stroke, ...extra }]
/** A stroke only (lines, arrows), round-capped. */
export const line = (d: string, stroke: Paint = 'L', width = 1, extra: Attrs = {}): Shape => path(d, 'none', stroke, { strokeWidth: width, ...extra })
/** A filled shape without an outline (glyphs, bands). */
export const fill = (d: string, paint: Paint = 'L', extra: Attrs = {}): Shape => path(d, paint, 'none', extra)
export const group = (attrs: Attrs, ...children: Shape[]): Shape => ['g', attrs, children]

// ------------------------------------------------------------------ building blocks, 16 px

/** A document with a folded corner (x 3.5–12.5, y 1.5–14.5). */
export const doc16 = (): Shape[] => [path('M3.5 1.5h6l3 3v10h-9z', 'P'), path('M9.5 1.5v3h3z', 'S', 'L', { strokeLinejoin: 'round' })]
/** Text lines on a document. */
export const docLines16 = (paint: Paint = 'S', ys = [7.5, 9.5, 11.5]): Shape[] => ys.map((y, i) => line(`M5.5 ${y}h${i === ys.length - 1 ? 3 : 5}`, paint))
/** A worksheet: frame, green header row and grid (x 1.5–14.5, y 2.5–13.5). */
export const sheet16 = (x = 1.5, y = 2.5, w = 13, h = 11): Shape[] => [
  rect(x, y, w, h, 'P'),
  rect(x + 0.5, y + 0.5, w - 1, 2.5, 'G', 'none'),
  line(`M${x} ${y + 3}h${w}`, 'g'),
  line(`M${x + Math.round(w / 3)} ${y + 3}v${h - 3}M${x + Math.round((2 * w) / 3)} ${y + 3}v${h - 3}M${x} ${y + 3 + Math.round((h - 3) / 2)}h${w}`, 'S'),
]
/** A closed folder (x 1.5–14.5, y 2.5–13.5). */
export const folder16 = (): Shape[] => [path('M1.5 13.5v-11h4.5l1.5 1.5h7v9.5z', 'a'), path('M1.5 13.5V5.5h13v8z', 'A')]
/** An open folder with a page showing. */
export const folderOpen16 = (): Shape[] => [
  path('M1.5 13.5v-11h4.5l1.5 1.5h6v2.5', 'a'),
  rect(3.5, 5.5, 9, 5, 'P'),
  path('M1.5 13.5l2.2-6.5h11.8l-2.2 6.5z', 'A'),
]
/** A clipboard (board x 2.5–12.5). */
export const clipboard16 = (): Shape[] => [rect(2.5, 2.5, 10, 12, 'a', 'L', { rx: 1 }), rect(5.5, 1.5, 4, 2.5, 'S', 'L', { rx: 0.5 })]
/** A pencil from the bottom-left corner up to the right (badge-sized, 8 px). */
export const pencil16 = (dx = 0, dy = 0): Shape[] => [
  group({ transform: `translate(${dx} ${dy})` },
    path('M9.2 12.8l4.6-4.6 1.9 1.9-4.6 4.6z', 'a', 'L', { strokeLinejoin: 'round' }),
    path('M9.2 12.8l-.8 2.7 2.7-.8z', 'P', 'L', { strokeLinejoin: 'round' }),
    line('M12.9 9.1l1.9 1.9', 'L', 0.8)),
]
/** A paint brush, bristles bottom-left. */
export const brush16 = (): Shape[] => [
  path('M8.6 8.9l5.3-5.3a1.25 1.25 0 0 0-1.8-1.8L6.8 7.1z', 'b', 'L', { strokeLinejoin: 'round' }),
  path('M5.3 6.6l3.9 3.9-1.5 1.5-3.9-3.9z', 'S', 'L', { strokeLinejoin: 'round' }),
  path('M3.8 8.1l3.9 3.9c-1.2 1.6-3.3 2.6-6.2 2.6 0-2.9 1-5 2.3-6.5z', 'a', 'L', { strokeLinejoin: 'round' }),
]
/** A filter funnel. */
export const funnel16 = (paint: Paint = 'b'): Shape[] => [path('M1.5 2.5h13l-5 5.5v5l-3 1.5V8z', paint, 'L', { strokeLinejoin: 'round' })]
/** Three chart bars on a base line. */
export const bars16 = (paints: Paint[] = ['b', 'g', 'a']): Shape[] => [
  rect(2.5, 8.5, 3, 5, paints[0]),
  rect(6.5, 4.5, 3, 9, paints[1]),
  rect(10.5, 6.5, 3, 7, paints[2]),
  line('M1 13.5h14'),
]
/** A database drum (x 2.5–11.5). */
export const drum16 = (paint: Paint = 'B'): Shape[] => [
  path('M2.5 3.5v8c0 1.1 2 2 4.5 2s4.5-.9 4.5-2v-8', paint),
  ['ellipse', { cx: 7, cy: 3.5, rx: 4.5, ry: 2, fill: 'P', stroke: 'L' }],
  line('M2.5 7.5c0 1.1 2 2 4.5 2s4.5-.9 4.5-2', 'L', 0.8),
]
/** A magnifying glass; lens tinted. */
export const magnifier16 = (cx = 6.5, cy = 6.5, r = 4.5): Shape[] => [
  line(`M${cx + r * 0.72} ${cy + r * 0.72}l${8.5 - r} ${8.5 - r}`, 'L', 2.4),
  circle(cx, cy, r, 'B'),
  line(`M${cx - r * 0.55} ${cy - r * 0.05}a${r * 0.6} ${r * 0.6} 0 0 1 ${r * 0.5}-${r * 0.5}`, 'P', 1),
]
const COG16 = 'M12.34 5.52L14.26 5.92L14.26 10.08L12.34 10.48L12.32 10.52L12.93 12.39L9.33 14.46L8.02 13L7.98 13L6.67 14.46L3.07 12.39L3.68 10.52L3.66 10.48L1.74 10.08L1.74 5.92L3.66 5.52L3.68 5.48L3.07 3.61L6.67 1.54L7.98 3L8.02 3L9.33 1.54L12.93 3.61L12.32 5.48z'
/** A gear. */
export const gear16 = (paint: Paint = 'S'): Shape[] => [path(COG16, paint, 'L', { strokeLinejoin: 'round' }), circle(8, 8, 2.2, 'P')]
/** A padlock, body at (x, y), 7 × 5.5. */
export const padlock16 = (x = 8.5, y = 9): Shape[] => [
  path(`M${x + 1.5} ${y}v-1.5a2 2 0 0 1 4 0V${y}`, 'none', 'L', { strokeWidth: 1.3 }),
  rect(x, y, 7, 5.5, 'a', 'L', { rx: 0.8 }),
  line(`M${x + 3.5} ${y + 2}v1.5`, 'L', 1.2),
]
/** A round badge in the bottom-right corner with a glyph: plus, check, cross or right arrow. */
export const badge16 = (glyph: 'plus' | 'check' | 'cross' | 'arrow', paint: Paint = 'g'): Shape[] => {
  const g = { plus: 'M11.5 9.3v4.4M9.3 11.5h4.4', check: 'M9.6 11.6l1.3 1.3 2.5-2.7', cross: 'M10 10l3 3M13 10l-3 3', arrow: 'M9.4 11.5h4M11.8 9.7l1.8 1.8-1.8 1.8' }[glyph]
  return [circle(11.5, 11.5, 3.8, paint, 'P', { strokeWidth: 1 }), line(g, 'W', 1.4, { strokeLinecap: 'round', strokeLinejoin: 'round' })]
}
/** A person (head and shoulders) for sharing icons. */
export const person16 = (x: number, y: number, s = 1, paint: Paint = 'b'): Shape[] => [
  group({ transform: `translate(${x} ${y}) scale(${s})` },
    path('M-4.5 5.5c0-3 2-4.8 4.5-4.8s4.5 1.8 4.5 4.8z', paint, 'L', { strokeLinejoin: 'round', vectorEffect: 'non-scaling-stroke' }),
    circle(0, -2.5, 2.4, paint, 'L', { vectorEffect: 'non-scaling-stroke' })),
]

// ------------------------------------------------------------------ building blocks, 32 px

export const doc32 = (): Shape[] => [path('M6.5 2.5h13l6 6v21h-19z', 'P'), path('M19.5 2.5v6h6z', 'S', 'L', { strokeLinejoin: 'round' })]
/** A worksheet, 32 px: frame, header row, row-number column, grid. */
export const sheet32 = (x = 3.5, y = 5.5, w = 25, h = 22): Shape[] => {
  const cols = [x + 4, x + 4 + Math.round((w - 4) / 2)]
  const rows = [y + 4, y + 4 + Math.round((h - 4) / 3), y + 4 + Math.round((2 * (h - 4)) / 3)]
  return [
    rect(x, y, w, h, 'P'),
    rect(x + 0.5, y + 0.5, w - 1, 3.5, 'G', 'none'),
    rect(x + 0.5, y + 4, 3.5, h - 4.5, 'G', 'none'),
    line(`M${x} ${rows[0]}h${w}M${cols[0]} ${y}v${h}`, 'g'),
    line(`M${cols[1]} ${y}v${h}M${x} ${rows[1]}h${w}M${x} ${rows[2]}h${w}`, 'S'),
  ]
}
export const clipboard32 = (): Shape[] => [
  rect(4.5, 4.5, 19, 25, 'a', 'L', { rx: 2 }),
  rect(7.5, 7.5, 13, 19, 'A', 'none', { rx: 0.5 }),
  rect(9.5, 2.5, 9, 5, 'S', 'L', { rx: 1.5 }),
  rect(12.5, 3.5, 3, 1.5, 'P', 'none', { rx: 0.75 }),
]
export const padlock32 = (x = 15.5, y = 17.5): Shape[] => [
  path(`M${x + 3} ${y}v-3a4 4 0 0 1 8 0v3`, 'none', 'L', { strokeWidth: 2.6 }),
  path(`M${x + 3} ${y}v-3a4 4 0 0 1 8 0v3`, 'none', 'S', { strokeWidth: 1 }),
  rect(x, y, 14, 11, 'a', 'L', { rx: 1.5 }),
  rect(x + 1, y + 1, 12, 2, 'A', 'none', { rx: 0.5 }),
  circle(x + 7, y + 5, 1.6, 'L', 'none'),
  fill(`M${x + 6.2} ${y + 5.5}h1.6l.4 3h-2.4z`, 'L'),
]
export const magnifier32 = (cx = 13, cy = 13, r = 9): Shape[] => [
  line(`M${cx + 6.6} ${cy + 6.6}l7.5 7.5`, 'L', 4.5),
  line(`M${cx + 6.6} ${cy + 6.6}l7.5 7.5`, 'S', 2.2),
  circle(cx, cy, r, 'B', 'L', { strokeWidth: 1.5 }),
  line(`M${cx - 5} ${cy - 1}a5.5 5.5 0 0 1 4-4`, 'P', 1.6),
]
/** A four-pointed sparkle (AI), centred on (x, y), radius r. */
export const sparkle = (x: number, y: number, r: number, paint: Paint = 'p', stroke: Paint = 'L', w = 1): Shape => {
  const k = r * 0.28
  return path(`M${x} ${y - r}C${x + k * 0.4} ${y - k} ${x + k} ${y - k * 0.4} ${x + r} ${y}C${x + k} ${y + k * 0.4} ${x + k * 0.4} ${y + k} ${x} ${y + r}C${x - k * 0.4} ${y + k} ${x - k} ${y + k * 0.4} ${x - r} ${y}C${x - k} ${y - k * 0.4} ${x - k * 0.4} ${y - k} ${x} ${y - r}z`, paint, stroke, { strokeWidth: w, strokeLinejoin: 'round' })
}
export const badge32 = (glyph: 'plus' | 'check' | 'arrow', paint: Paint = 'g'): Shape[] => {
  const g = { plus: 'M24 19.5v9M19.5 24h9', check: 'M20 24.3l2.8 2.8 5-5.4', arrow: 'M19.5 24h8M24.5 20.5l3.5 3.5-3.5 3.5' }[glyph]
  return [circle(24, 24, 7.5, paint, 'P', { strokeWidth: 1.5 }), line(g, 'W', 2.4)]
}

// ------------------------------------------------------------------ renderers

const CAMEL = /[A-Z]/g
/** The outline of a filled shape: black in Dark and Blackout, where bare lines stay light (icons.css). */
const EDGE = 'var(--ico-edge, var(--ico-line))'
/** Is a shape's line an outline: round its own fill, a frame laid over what is drawn, or a wide line that a later one is drawn inside? */
const isEdge = ([tag, attrs]: Shape, later: Shape[]): boolean =>
  attrs.stroke === 'L' && attrs.fill !== 'L' && (tag === 'rect' || tag === 'circle' || (attrs.fill !== undefined && attrs.fill !== 'none')
    || (attrs.d !== undefined && later.some(([, other]) => other.d === attrs.d && other.stroke !== 'L')))

const paintOf = (value: string | number, channel: string): string | number =>
  value === 'C' ? channel : typeof value === 'string' && value.length === 1 && value in PAINT ? PAINT[value as keyof typeof PAINT] : value

function attrsFor(shape: Shape, later: Shape[], channel: string, dom: boolean): Attrs {
  const attrs = shape[1]
  const edge = isEdge(shape, later)
  const out: Attrs = {}
  for (const [k, v] of Object.entries(attrs)) {
    const key = dom ? k.replace(CAMEL, (c) => `-${c.toLowerCase()}`) : k
    out[key] = k === 'stroke' && edge ? EDGE : k === 'fill' || k === 'stroke' ? paintOf(v, channel) : v
  }
  return out
}

export interface RenderOptions {
  className?: string
  style?: Record<string, unknown>
  /** The live colour for 'C' shapes (font and fill colour bars). */
  channel?: string
  title?: string
}

const ROOT = { fill: 'none', strokeLinecap: 'round', strokeLinejoin: 'miter', strokeWidth: 1, 'aria-hidden': 'true', focusable: 'false' }

export function rootAttrs(grid: 16 | 32, size: number, opts: RenderOptions): Attrs {
  return { ...ROOT, viewBox: `0 0 ${grid} ${grid}`, width: size, height: size, className: `sa-ico sa-ico-${size >= 24 ? 32 : 16}${opts.className ? ` ${opts.className}` : ''}` }
}

type CreateElement = (tag: string, props: Record<string, unknown> | null, ...children: unknown[]) => unknown

/** React elements for a list of shapes (createElement is passed in so this file needs no React). */
export function toReact(h: CreateElement, shapes: Shape[], channel: string): unknown[] {
  return shapes.map((shape, i) => { const [tag, , children] = shape; return h(tag, attrsFor(shape, shapes.slice(i + 1), channel, false), ...(children ? toReact(h, children, channel) : [])) })
}

const NS = 'http://www.w3.org/2000/svg'
/** DOM nodes for a list of shapes (the ribbon's folded-group buttons, the dev gallery). */
export function toDom(doc: Document, shapes: Shape[], channel: string): SVGElement[] {
  return shapes.map((shape, i) => {
    const [tag, , children] = shape
    const el = doc.createElementNS(NS, tag)
    for (const [k, v] of Object.entries(attrsFor(shape, shapes.slice(i + 1), channel, true))) el.setAttribute(k, String(v))
    if (children) el.append(...toDom(doc, children, channel))
    return el
  })
}
