/**
 * Icon drawings for the ribbon's View, Finance, Review, Developer and Help tabs, the app's own
 * ribbon icons (src/univer/extra-icons.ts) and the right-click menus (cells, row and column
 * headers, drawings). Same style as art.ts: filled shapes, paper fills, a crisp 1 px outline on the
 * .5 grid, at most three or four colours, 16 px and (for large buttons and folded groups) 32 px
 * drawn separately.
 *
 * Dark themes draw light objects (near-white paper, pale tints) and a light grey outline, so
 * detail that must be read on paper or a tint is drawn in shade (S) or an accent, never in line (L).
 *
 * Colour meanings: green = sheets and cells, blue = documents, info, links, views, red = delete,
 * remove, errors, amber = folders, styles, highlights, comments, coins, purple = AI, teal = sharing
 * and plugins, orange = loops and exports.
 */
import {
  badge16, badge32, circle, clipboard16, clipboard32, doc16, doc32, drum16, fill, folder16, group, line,
  magnifier16, padlock16, padlock32, path, pencil16, person16, rect, sheet16, sheet32, sparkle,
  type IconArt, type Paint, type Shape,
} from './kit'

// ------------------------------------------------------------------ helpers

const J = { strokeLinejoin: 'round' } as const
/** A path template whose numbers are rounded to two places. */
const d = (s: TemplateStringsArray, ...v: number[]): string => s.reduce((a, t, i) => a + t + (i < v.length ? Math.round(v[i] * 100) / 100 : ''), '')
const ellipse = (cx: number, cy: number, rx: number, ry: number, f: Paint = 'P', s: Paint = 'L'): Shape => ['ellipse', { cx, cy, rx, ry, fill: f, stroke: s }]
/** A thick stroke with a lighter core (metal parts: scissors, shackles). */
const metal = (dd: string, w: number, core: Paint = 'S'): Shape[] => [line(dd, 'L', w), line(dd, core, w - 1.6)]

type Glyph = 'plus' | 'minus' | 'cross' | 'check' | 'down' | 'up' | 'right' | 'left' | 'eq'
const GLYPH: Record<Glyph, (x: number, y: number, k: number) => string> = {
  plus: (x, y, k) => d`M${x} ${y - 2 * k}v${4 * k}M${x - 2 * k} ${y}h${4 * k}`,
  minus: (x, y, k) => d`M${x - 2 * k} ${y}h${4 * k}`,
  eq: (x, y, k) => d`M${x - 2 * k} ${y - k}h${4 * k}M${x - 2 * k} ${y + k}h${4 * k}`,
  cross: (x, y, k) => d`M${x - 1.5 * k} ${y - 1.5 * k}l${3 * k} ${3 * k}m0 ${-3 * k}l${-3 * k} ${3 * k}`,
  check: (x, y, k) => d`M${x - 1.9 * k} ${y}l${1.3 * k} ${1.3 * k} ${2.5 * k} ${-2.7 * k}`,
  down: (x, y, k) => d`M${x} ${y - 2.2 * k}v${4 * k}M${x - 1.7 * k} ${y}l${1.7 * k} ${1.8 * k} ${1.7 * k} ${-1.8 * k}`,
  up: (x, y, k) => d`M${x} ${y + 2.2 * k}v${-4 * k}M${x - 1.7 * k} ${y}l${1.7 * k} ${-1.8 * k} ${1.7 * k} ${1.8 * k}`,
  right: (x, y, k) => d`M${x - 2.2 * k} ${y}h${4 * k}M${x} ${y - 1.7 * k}l${1.8 * k} ${1.7 * k} ${-1.8 * k} ${1.7 * k}`,
  left: (x, y, k) => d`M${x + 2.2 * k} ${y}h${-4 * k}M${x} ${y - 1.7 * k}l${-1.8 * k} ${1.7 * k} ${1.8 * k} ${1.7 * k}`,
}
/** A round badge with a glyph, anywhere (k = 2 on the 32 grid); a paper ring keeps it apart from what is behind. */
const mark = (x: number, y: number, g: Glyph, paint: Paint = 'g', k = 1): Shape[] => [circle(x, y, 3.8 * k, paint, 'P', { strokeWidth: k }), line(GLYPH[g](x, y, k), 'W', 1.4 * k, J)]
/** A plain paper disc (no outline) setting a small symbol off the drawing behind it. */
const halo = (x: number, y: number, r: number): Shape => circle(x, y, r, 'P', 'none')

/** Two curved arrows round (cx, cy): refresh, loops. */
const cycle = (cx: number, cy: number, r: number, paint: Paint = 'g', w = 1.3, head = 2): Shape[] => {
  const out: Shape[] = []
  for (const s of [1, -1]) {
    const ex = cx + s * r * 0.707, ey = cy - s * r * 0.707
    const t = s * 0.707 * head
    out.push(line(d`M${cx - s * r} ${cy}A${r} ${r} 0 0 1 ${ex} ${ey}`, paint, w))
    out.push(fill(d`M${ex + t} ${ey + t}L${ex + t} ${ey - t}L${ex - t} ${ey + t}z`, paint))
  }
  return out
}
/** A refresh badge: paper disc, two arrows. */
const refreshMark = (x: number, y: number, paint: Paint = 'g', k = 1): Shape[] => [circle(x, y, 4.2 * k, 'P', 'L', { strokeWidth: k }), ...cycle(x, y, 2.4 * k, paint, 1.2 * k, 1.5 * k)]

/** A clock face (blue hands, so they read on paper in every theme). */
const clock = (cx: number, cy: number, r: number, k = 1): Shape[] => [
  circle(cx, cy, r, 'P'),
  line(d`M${cx} ${cy - r + k}v${k}M${cx + r - k} ${cy}h${-k}M${cx} ${cy + r - k}v${-k}M${cx - r + k} ${cy}h${k}`, 'S', k),
  line(d`M${cx} ${cy - r * 0.6}V${cy}l${r * 0.42} ${r * 0.32}`, 'b', 1.2 * k, J),
]

/** A speech bubble, tail bottom-left. */
const bubble = (x: number, y: number, w: number, h: number, paint: Paint = 'A', k = 1): Shape =>
  path(d`M${x} ${y}h${w}v${h}H${x + 4.5 * k}l${-2.5 * k} ${2.5 * k}v${-2.5 * k}H${x}z`, paint, 'L', J)

/** An eye: open (blue iris) or shut (grey iris, red slash). */
const eye = (cx: number, cy: number, k = 1, shut = false): Shape[] => {
  const slash = d`M${cx - 6 * k} ${cy + 5.5 * k}l${12 * k} ${-11 * k}`
  return [
    path(d`M${cx - 7 * k} ${cy}c${1.8 * k} ${-3 * k} ${4.3 * k} ${-4.5 * k} ${7 * k} ${-4.5 * k}s${5.2 * k} ${1.5 * k} ${7 * k} ${4.5 * k}c${-1.8 * k} ${3 * k} ${-4.3 * k} ${4.5 * k} ${-7 * k} ${4.5 * k}s${-5.2 * k} ${-1.5 * k} ${-7 * k} ${-4.5 * k}z`, 'P', 'L', J),
    circle(cx, cy, 2.6 * k, shut ? 'S' : 'b'),
    circle(cx - 0.9 * k, cy - 0.9 * k, 0.7 * k, 'W', 'none'),
    ...(shut ? [line(slash, 'P', 3.2 * k), line(slash, 'r', 1.4 * k)] : []),
  ]
}

/** A stack of coins, the top one's face at (cx, top). */
const coins = (cx: number, top: number, rx: number, ry: number, n: number, h: number): Shape[] => {
  const out: Shape[] = []
  for (let i = n - 1; i >= 0; i--) {
    const y = top + i * h
    out.push(path(d`M${cx - rx} ${y}v${h}a${rx} ${ry} 0 0 0 ${2 * rx} 0v${-h}`, 'a'), ellipse(cx, y, rx, ry, 'A'))
  }
  return out
}

/** A gear with t teeth (outer radius ro, root ri) and a hole. */
const cog = (cx: number, cy: number, ro: number, ri: number, t: number, paint: Paint = 'S'): Shape[] => {
  const step = Math.PI / t
  const pts: string[] = []
  for (let i = 0; i < t; i++) {
    const a = i * 2 * step
    for (const [r, o] of [[ri, -0.62], [ro, -0.32], [ro, 0.32], [ri, 0.62]] as const) pts.push(d`${cx + r * Math.cos(a + o * step)} ${cy + r * Math.sin(a + o * step)}`)
  }
  return [path(`M${pts.join('L')}z`, paint, 'L', J), circle(cx, cy, ri * 0.45, 'P')]
}

/** A shield (integrity). */
const shield = (cx: number, top: number, w: number, h: number, paint: Paint = 'G'): Shape =>
  path(d`M${cx} ${top}l${w / 2} ${h * 0.16}v${h * 0.32}c0 ${h * 0.28} ${-w * 0.2} ${h * 0.44} ${-w / 2} ${h * 0.52}c${-w * 0.3} ${-h * 0.08} ${-w / 2} ${-h * 0.24} ${-w / 2} ${-h * 0.52}v${-h * 0.32}z`, paint, 'L', J)

/** A window: paper body, coloured title bar. */
const win = (x: number, y: number, w: number, h: number, bar: Paint = 'b', barH = 3): Shape[] => [
  rect(x, y, w, h, 'P'),
  rect(x + 0.5, y + 0.5, w - 1, barH - 0.5, bar, 'none'),
  line(d`M${x} ${y + barH}h${w}`),
]

/** A 3 × 3 grid of cells (x 1.5–14.5); highlights are drawn under the grid lines. */
const cells16 = (...under: Shape[]): Shape[] => [rect(1.5, 1.5, 13, 13, 'P', 'none'), ...under, line('M5.5 1.5v13M10.5 1.5v13M1.5 5.5h13M1.5 10.5h13', 'S'), rect(1.5, 1.5, 13, 13, 'none')]
/** A highlighted band: inserted (green) or removed (grey, red edge). */
const band = (x: number, y: number, w: number, h: number, removed = false): Shape => rect(x, y, w, h, removed ? 'S' : 'G', removed ? 'r' : 'g')

/** A 32 px grid: frame and lines at the given x and y. */
const cells32 = (x: number, y: number, w: number, h: number, xs: number[], ys: number[], ...under: Shape[]): Shape[] => [
  rect(x, y, w, h, 'P', 'none'), ...under,
  line(xs.map((v) => `M${v} ${y}v${h}`).join('') + ys.map((v) => `M${x} ${v}h${w}`).join(''), 'S'),
  rect(x, y, w, h, 'none'),
]

/** A pencil, 32 px, tip at the bottom left. */
const pencil32 = (): Shape[] => [
  path('M18.5 25.5l9-9 3.5 3.5-9 9z', 'a', 'L', J),
  path('M18.5 25.5l-1.8 5.3 5.3-1.8z', 'P', 'L', J),
  fill('M17.3 29l-.6 1.8 1.8-.6z', 'L'),
  line('M25.3 18.7l3.5 3.5', 'L'),
]

/** A sticky note with a folded corner. */
const note16 = (): Shape[] => [path('M2.5 2.5h11v7l-4 4h-7z', 'A', 'L', J), path('M13.5 9.5h-4v4', 'a', 'L', J), line('M4.5 5.5h7M4.5 7.5h5', 'a')]

/** Branch graph: main line, a branch and its nodes. */
const branch16 = (paint: Paint = 'g'): Shape[] => [
  line('M4.5 2.5v11', 'L', 1.4),
  line('M4.5 10c0-3.5 7-2.5 7-6', paint, 1.4),
  circle(4.5, 3, 1.8, 'P'), circle(4.5, 13, 1.8, 'P'), circle(11.5, 3.5, 1.8, paint),
]
const branch32 = (paint: Paint = 'g'): Shape[] => [
  line('M8.5 5v22', 'L', 2.4),
  line('M8.5 21c0-7 14-5 14-12', 'L', 3.4), line('M8.5 21c0-7 14-5 14-12', paint, 1.6),
  circle(8.5, 6, 3.5, 'P'), circle(8.5, 26, 3.5, 'P'), circle(22.5, 7, 3.5, paint),
]

/** A bank: roof, columns, steps. */
const bank16 = (): Shape[] => [
  path('M1.5 5.5L8 1.5l6.5 4z', 'B', 'L', J),
  rect(2.5, 6.5, 3, 5), rect(6.5, 6.5, 3, 5), rect(10.5, 6.5, 3, 5),
  rect(1.5, 11.5, 13, 3, 'S'),
]
const bank32 = (): Shape[] => [
  path('M2.5 10.5L16 2.5l13.5 8z', 'B', 'L', J),
  circle(16, 7.2, 1.6, 'a'),
  rect(3.5, 10.5, 25, 2.5, 'S'),
  ...[5.5, 12.5, 19.5, 26.5].map((x) => rect(x - 1.5, 13, 3, 10.5, 'P')),
  rect(2.5, 23.5, 27, 3, 'S'), rect(0.5, 26.5, 31, 3, 'S'),
]

/** A light bulb. */
const bulb16 = (): Shape[] => [
  path('M8 1.5a4.5 4.5 0 0 0-2.6 8.2c.4.3.6.8.6 1.3v.5h4V11c0-.5.2-1 .6-1.3A4.5 4.5 0 0 0 8 1.5z', 'a', 'L', J),
  line('M6 4.6a2.4 2.4 0 0 1 2-1.3', 'W', 1.1),
  rect(5.5, 11.5, 5, 3, 'S', 'L', { rx: 0.8 }),
]
const bulb32 = (): Shape[] => [
  line('M16 .5v2.5M5.5 4.5L7.3 6.3M26.5 4.5l-1.8 1.8M1.5 14h2.5M28 14h2.5', 'a', 1.6),
  path('M16 4a9 9 0 0 0-5.3 16.3c.8.6 1.3 1.6 1.3 2.6v1.6h8v-1.6c0-1 .5-2 1.3-2.6A9 9 0 0 0 16 4z', 'a', 'L', J),
  path('M13.5 24.5v-6l-2-3M18.5 24.5v-6l2-3', 'none', 'o'),
  line('M11.5 9.5a5 5 0 0 1 4-2.5', 'W', 1.8),
  rect(11.5, 24.5, 9, 5, 'S', 'L', { rx: 1.5 }),
  line('M12 27h8', 'P'),
]

/** A notebook with spiral rings. */
const notebook = (x: number, y: number, w: number, h: number, k = 1): Shape[] => {
  const rings: string[] = []
  for (let r = y + 2.5 * k; r < y + h - k; r += 3 * k) rings.push(d`M${x - 1.5 * k} ${r}h${3 * k}`)
  return [rect(x, y, w, h, 'b', 'L', { rx: k }), rect(x + 2.5 * k, y + 2.5 * k, w - 5 * k, 4 * k, 'P', 'L'), line(rings.join(''), 'L', 1.2 * k)]
}

/** The lifebuoy: a red ring with four paper bands. */
const lifebuoy = (cx: number, cy: number, r: number, k = 1): Shape[] => {
  const mid = r * 0.72
  const c = 2 * Math.PI * mid
  return [
    circle(cx, cy, mid, 'none', 'r', { strokeWidth: r * 0.56 }),
    circle(cx, cy, mid, 'none', 'P', { strokeWidth: r * 0.56, strokeDasharray: d`${c * 0.11} ${c * 0.14}`, strokeDashoffset: d`${c * 0.055 - c / 8}`, strokeLinecap: 'butt' }),
    circle(cx, cy, r, 'none', 'L', { strokeWidth: k }),
    circle(cx, cy, r * 0.44, 'none', 'L', { strokeWidth: k }),
  ]
}

/** Sorting: three bars (short → long when ascending) and a blue arrow. */
const sortBars = (asc: boolean, expand = false): Shape[] => [
  ...(expand ? [rect(6.5, 0.5, 9, 15, 'none', 'S', { strokeDasharray: '1.5 1', strokeLinecap: 'butt' })] : []),
  ...[1.5, 6.5, 11.5].map((y, i) => rect(7.5, y, 3 + 2 * (asc ? i : 2 - i), 3, 'G', 'g')),
  line('M3.5 1.5v11', 'b', 1.4),
  path('M3.5 15L1 11.5h5z', 'b', 'none'),
]

/** Stroked glyphs (format icons). */
const glyph = (dd: string, paint: Paint = 'L', w = 1.4): Shape => line(dd, paint, w, J)
/** Accounting's double underline. */
const dbl = (x: number, w: number): Shape => line(d`M${x} 12.5h${w}M${x} 14.5h${w}`, 'g', 1)

/** Drawing order: a back and a front square, an arrow, perhaps a bar (to the very front/back). */
const order = (blueInFront: boolean, bar: boolean): Shape[] => [
  ...(blueInFront
    ? [rect(5.5, 5.5, 9, 9, 'S'), rect(1.5, 1.5, 9, 9, 'B'), line('M13 10V4.5M11.3 6.2 13 4.5l1.7 1.7', 'b', 1.3, J), ...(bar ? [line('M11 2.5h4', 'b', 1.3)] : [])]
    : [rect(5.5, 5.5, 9, 9, 'B'), rect(1.5, 1.5, 9, 9, 'S'), line('M5.5 10.5v-5h5', 'b', 1, { strokeDasharray: '1 1' }), line('M3 6v5.5M1.3 9.8 3 11.5l1.7-1.7', 'b', 1.3, J), ...(bar ? [line('M1 13.5h4', 'b', 1.3)] : [])]),
]

/** Fork: one path splitting into three scenarios (green, amber, red). */
const fork16 = (): Shape[] => [
  line('M3 8h2.5c2.5 0 2.5-4.5 5-4.5M5.5 8H10.5M5.5 8c2.5 0 2.5 4.5 5 4.5', 'L', 1.2),
  circle(3, 8, 1.6, 'P'), circle(12, 3.5, 2, 'g'), circle(12, 8, 2, 'a'), circle(12, 12.5, 2, 'r'),
]
const fork32 = (): Shape[] => [
  line('M6 16h5c5 0 5-9 10-9M11 16h10M11 16c5 0 5 9 10 9', 'L', 2),
  circle(5, 16, 3, 'P'), circle(24, 7, 4, 'g'), circle(24, 16, 4, 'a'), circle(24, 25, 4, 'r'),
  line('M22.3 7.2l1.2 1.2 2.4-2.6', 'W', 1.4, J), line('M22 16h4', 'W', 1.4), line('M22.5 23.5l3 3M25.5 23.5l-3 3', 'W', 1.4),
]

/** Candlestick: wick and body. */
const candle = (x: number, top: number, bottom: number, y: number, h: number, w: number, paint: Paint): Shape[] => [line(d`M${x} ${top}V${bottom}`, 'L'), rect(x - w / 2, y, w, h, paint)]

/** A small dashboard board. */
const board16 = (): Shape[] => [rect(1.5, 2.5, 11, 9, 'P', 'L', { rx: 1 }), rect(2, 3, 10, 2, 'b', 'none'), line('M1.5 5h11'), rect(3.5, 8, 1.5, 2, 'g', 'none'), rect(5.5, 6.5, 1.5, 3.5, 'g', 'none'), rect(7.5, 7.5, 1.5, 2.5, 'g', 'none')]

// ------------------------------------------------------------------ View

const VIEW: Record<string, IconArt> = {
  /** Custom Views: saved windows, one in front, an eye. */
  'wb-views-icon': {
    s: [rect(4.5, 1.5, 10, 8, 'B'), line('M4.5 3.5h10', 'L'), ...win(1.5, 5.5, 10, 9), line('M5 8.5v6M8 8.5v6M1.5 11.5h10', 'S'), halo(11.5, 11.5, 4), ...eye(11.5, 11.5, 0.5)],
    l: [
      rect(9.5, 2.5, 20, 15, 'B'), line('M9.5 6.5h20', 'L'),
      ...win(2.5, 9.5, 20, 19, 'b', 4),
      line('M8.5 13.5v15M15.5 13.5v15M2.5 18.5h20M2.5 23.5h20', 'S'),
      circle(23.5, 23.5, 7.5, 'P'), ...eye(23.5, 23.5, 0.85),
    ],
  },
  /** Appearance: a disc, half day (amber), half night (blue). */
  'wb-scheme-icon': {
    s: [circle(8, 8, 6.5, 'a'), path('M8 1.5a6.5 6.5 0 0 1 0 13z', 'b', 'L'), circle(10.5, 6, 0.7, 'W', 'none'), circle(11.5, 9.8, 0.6, 'W', 'none')],
    l: [
      line('M16 1v3M16 28v3M5.4 5.4l2.1 2.1M5.4 26.6l2.1-2.1M1 16h3', 'a', 1.6),
      circle(16, 16, 10.5, 'a', 'L', { strokeWidth: 1.5 }),
      path('M16 5.5a10.5 10.5 0 0 1 0 21z', 'b', 'L', { strokeWidth: 1.5 }),
      sparkle(21, 11, 2.4, 'W', 'none'), circle(22.5, 19.5, 1, 'W', 'none'), circle(19, 23, 0.8, 'W', 'none'),
    ],
  },
  'wb-scheme-system-icon': { s: [rect(1.5, 2.5, 13, 9, 'S', 'L', { rx: 1 }), rect(2.5, 3.5, 5.5, 7, 'P', 'none'), rect(8, 3.5, 5.5, 7, 'b', 'none'), line('M6 14.5h4M8 11.5v3')] },
  'wb-scheme-light-icon': { s: [line('M8 .5v2M8 13.5v2M.5 8h2M13.5 8h2M2.7 2.7l1.4 1.4M11.9 11.9l1.4 1.4M2.7 13.3l1.4-1.4M11.9 4.1l1.4-1.4', 'a', 1.3), circle(8, 8, 3.8, 'a')] },
  'wb-scheme-dark-icon': { s: [path('M10 1.8A6.5 6.5 0 1 0 14.2 10 5.2 5.2 0 0 1 10 1.8z', 'b', 'L', J), sparkle(12.8, 3.6, 2, 'a', 'none')] },
  'wb-scheme-blackout-icon': { s: [rect(1.5, 1.5, 13, 13, 'S', 'L', { rx: 2 }), path('M9.5 4a4.5 4.5 0 1 0 2.9 6.2 3.6 3.6 0 0 1-2.9-6.2z', 'a', 'none')] },
  'wb-scheme-paper-icon': { s: [path('M3.5 1.5h6l3 3v10h-9z', 'A'), path('M9.5 1.5v3h3z', 'a', 'L', J), line('M5.5 7.5h5M5.5 9.5h5M5.5 11.5h3', 'a')] },
  'wb-scheme-stealth-icon': { s: eye(8, 8, 1, true) },
  /** Terminal: a black screen with an amber prompt and an orange cursor. */
  'wb-scheme-terminal-icon': { s: [rect(1.5, 2.5, 13, 11, 'L', 'L', { rx: 1 }), line('M4 6l2 1.5L4 9', 'a', 1.3), rect(7.5, 9, 4, 1.4, 'o', 'none')] },
  'wb-customise-icon': {
    s: [
      path('M8 1.5c3.6 0 6.5 2.4 6.5 5.4 0 1.9-1.4 2.8-2.9 2.8h-1.2c-.8 0-1.3.6-1.3 1.3 0 .9.8 1.2.8 2 0 .9-.8 1.5-1.9 1.5-3.6 0-6.5-2.9-6.5-6.5S4.4 1.5 8 1.5z', 'P', 'L', J),
      circle(4.6, 7.4, 1.3, 'r', 'none'), circle(6.4, 4.3, 1.3, 'a', 'none'), circle(10, 4.2, 1.3, 'g', 'none'), circle(12.3, 6.9, 1.2, 'b', 'none'),
    ],
  },
  /** Gridlines: a sheet whose grid is the subject. */
  HideGridlinesIcon: {
    s: [rect(1.5, 1.5, 13, 13, 'P'), line('M4.75 1.5v13M8 1.5v13M11.25 1.5v13M1.5 4.75h13M1.5 8h13M1.5 11.25h13', 'g', 0.8), rect(1.5, 1.5, 13, 13, 'none')],
    l: [
      rect(2.5, 2.5, 27, 27, 'P'),
      line('M9.5 2.5v27M16.5 2.5v27M23.5 2.5v27M2.5 9.5h27M2.5 16.5h27M2.5 23.5h27', 'g'),
      rect(10, 10, 6, 6, 'G', 'none'), rect(9.5, 9.5, 7, 7, 'none', 'g', { strokeWidth: 2 }),
      rect(2.5, 2.5, 27, 27, 'none'),
    ],
  },
  /** Full Screen: a screen with corner arrows. */
  ExpandIcon: { s: [rect(4.5, 4.5, 7, 7, 'B'), line('M1.5 5V1.5H5M11 1.5h3.5V5M14.5 11v3.5H11M5 14.5H1.5V11', 'b', 1.4, J)] },
  FreezeToSelectedIcon: {
    s: [...cells16(rect(2, 2, 12, 3.5, 'B', 'none'), rect(2, 5.5, 3.5, 8.5, 'B', 'none')), line('M5.5 14.5v-9h9', 'b', 1.8)],
    l: [
      ...cells32(2.5, 2.5, 27, 27, [11.5, 20.5], [11.5, 20.5], rect(3, 3, 26, 8.5, 'B', 'none'), rect(3, 11.5, 8.5, 17.5, 'B', 'none')),
      line('M11.5 29.5v-18h18', 'b', 3),
      line('M20.5 20.5l6 6M26.5 20.5l-6 6M23.5 19v9M19 23.5h9', 'b', 1.2),
    ],
  },
  FreezeRowIcon: { s: [...cells16(rect(2, 2, 12, 3.5, 'B', 'none')), line('M1.5 5.5h13', 'b', 1.8)] },
  FreezeColumnIcon: { s: [...cells16(rect(2, 2, 3.5, 12, 'B', 'none')), line('M5.5 1.5v13', 'b', 1.8)] },
  CancelFreezeIcon: { s: [...cells16(), line('M5.5 14.5v-9h9', 'b', 1.4, { strokeDasharray: '2 1.5', strokeLinecap: 'butt' }), ...mark(11.5, 11.5, 'cross', 'r')] },
  ZoomInIcon: { s: [...magnifier16(6.5, 6.5, 4.5), line('M4.5 6.5h4M6.5 4.5v4', 'b', 1.3)] },
  'suggest-icon': { s: bulb16(), l: bulb32() },
  /** Dashboard Mode: a board with bars, a ring and a trend. */
  'dashboard-mode-icon': {
    s: [
      rect(1.5, 2.5, 13, 11, 'P', 'L', { rx: 1 }), rect(2, 3, 12, 2.5, 'b', 'none'), line('M1.5 5.5h13'),
      rect(3.5, 9.5, 1.5, 2.5, 'g', 'none'), rect(5.5, 7.5, 1.5, 4.5, 'g', 'none'), rect(7.5, 8.5, 1.5, 3.5, 'g', 'none'),
      circle(11.5, 9.5, 1.9, 'none', 'A', { strokeWidth: 1.6 }), path('M11.5 7.6a1.9 1.9 0 0 1 1.9 1.9', 'none', 'a', { strokeWidth: 1.6, strokeLinecap: 'butt' }),
    ],
    l: [
      rect(1.5, 3.5, 29, 25, 'P', 'L', { rx: 2 }), rect(2, 4, 28, 4.5, 'b', 'none'), line('M1.5 8.5h29'),
      circle(4.5, 6.2, 0.9, 'W', 'none'), circle(7.5, 6.2, 0.9, 'W', 'none'),
      rect(4.5, 11.5, 12, 9, 'G', 'none', { rx: 1 }),
      rect(6.5, 16.5, 2, 3, 'g'), rect(9.5, 13.5, 2, 6, 'g'), rect(12.5, 15.5, 2, 4, 'g'),
      circle(23.5, 16, 4, 'none', 'B', { strokeWidth: 3 }), path('M23.5 12a4 4 0 0 1 3.5 6', 'none', 'b', { strokeWidth: 3, strokeLinecap: 'butt' }), path('M27 18a4 4 0 0 1-6.2 1', 'none', 'a', { strokeWidth: 3, strokeLinecap: 'butt' }),
      line('M4.5 25.5l5-2.5 4 1.5 6-3.5 5 2 3-1.5', 'b', 1.4, J),
    ],
  },
  'dashboard-settings-icon': { s: [...board16(), halo(11.5, 11.5, 4.5), ...cog(11.5, 11.5, 4, 2.9, 7)] },
  /** Mark Input Cells: a blue input cell, a pencil. */
  'dashboard-input-icon': { s: [rect(1.5, 3.5, 11, 7, 'B', 'b'), line('M3.5 7h4', 'b', 1.4), ...pencil16(0, 0)] },
  'dashboard-unmark-icon': { s: [rect(1.5, 3.5, 11, 7, 'P'), line('M3.5 7h4', 'S', 1.4), ...mark(11.5, 11.5, 'cross', 'r')] },
  'dashboard-share-icon': { s: [...board16(), ...mark(11.5, 11.5, 'right', 't')] },
  'dashboard-arrange-icon': { s: [rect(3.5, 2.5, 7, 3, 'B'), rect(3.5, 6.5, 11, 3, 'G'), rect(3.5, 10.5, 5, 3, 'A'), line('M2 1v14', 'b', 1.4)] },
  'notebook-icon': {
    s: [...notebook(3.5, 1.5, 10, 13), line('M7.2 4.5l-1 1 1 1M9.8 4.5l1 1-1 1', 'b', 0.9), line('M5.5 10h6M5.5 12h4', 'W', 1)],
    l: [...notebook(6.5, 2.5, 21, 27, 2), line('M14 8l-2 2 2 2M20 8l2 2-2 2', 'b', 1.4, J), line('M17.6 7.5l-1.2 5', 'g', 1.2), line('M11.5 18.5h11M11.5 21.5h8M11.5 24.5h10', 'W', 1.4)],
  },
}

// ------------------------------------------------------------------ Finance

const FIN: Record<string, IconArt> = {
  /** Refresh Data: a price chart and a green refresh. */
  'finance-icon-refresh': {
    s: [line('M1 14.5h8', 'L'), rect(1.5, 9.5, 2, 5, 'B', 'none'), rect(4.5, 6.5, 2, 8, 'B', 'none'), line('M1.5 8.5l3-3 2.5 1.5L11 2.5', 'b', 1.4, J), ...refreshMark(11.5, 11, 'g')],
    l: [
      line('M2 29.5h14', 'L'), rect(3.5, 19.5, 4, 10, 'B'), rect(9.5, 13.5, 4, 16, 'B'),
      line('M3 16l7-7 5 3 9-9', 'b', 2, J), path('M25.5 2v5.5L20 2z', 'b', 'none'),
      circle(23, 22, 8, 'P', 'L', { strokeWidth: 1.2 }), ...cycle(23, 22, 4.8, 'g', 2.2, 2.6),
    ],
  },
  /** Market Data: candlesticks and a trend. */
  'finance-icon-market': {
    s: [...candle(3.5, 4, 13, 5.5, 5, 3, 'g'), ...candle(8, 1.5, 10, 3.5, 5, 3, 'r'), ...candle(12.5, 4, 14.5, 6.5, 5, 3, 'g'), line('M1 14.5h14', 'S')],
    l: [
      line('M1.5 29.5h29', 'S'),
      ...candle(7.5, 10, 27, 13.5, 9, 5, 'g'), ...candle(14.5, 5, 21, 7.5, 9, 5, 'r'), ...candle(21.5, 9, 25, 11.5, 9, 5, 'g'), ...candle(27.5, 3, 15, 5.5, 6, 3, 'g'),
      line('M3 23l6-6 6 3 13-14', 'b', 1.6, J),
    ],
  },
  /** Model Check: a sheet with a green tick. */
  'finance-icon-check': { s: [...sheet16(), ...badge16('check', 'g')], l: [...sheet32(2.5, 3.5, 25, 22), ...badge32('check', 'g')] },
  /** Check Model (integrity): a shield with a tick. */
  'finance-icon-integrity-shield': {
    s: [shield(8, 1.5, 12, 13.5, 'G'), line('M5.3 8.2l1.9 1.9 3.6-3.9', 'g', 1.8, J)],
    l: [shield(16, 2.5, 24, 27, 'G'), path('M16 5.5l9 2.6V13c0 6-3.6 9.2-9 11z', 'g', 'none'), line('M10.5 15.5l4 4 7.5-8', 'L', 4.2, J), line('M10.5 15.5l4 4 7.5-8', 'W', 2.2, J)],
  },
  /** Colour by Type: inputs blue, formulas dark, links green. */
  'finance-icon-colour': {
    s: [rect(1.5, 1.5, 13, 13, 'P'), line('M1.5 5.5h13M1.5 10h13', 'S'), line('M3.5 3.5h6', 'b', 1.6), line('M3.5 7.8h8', 'S', 1.6), line('M3.5 12.3h5', 'g', 1.6), rect(1.5, 1.5, 13, 13, 'none')],
  },
  /** Build Model: three statements stacked, a green plus. */
  'finance-icon-build': {
    s: [rect(5.5, 1.5, 9, 9, 'S'), rect(3.5, 3.5, 9, 9, 'B'), ...sheet16(1.5, 5.5, 9, 9), ...badge16('plus', 'g')],
    l: [rect(11.5, 2.5, 18, 18, 'S'), rect(7.5, 6.5, 18, 18, 'B'), line('M10 10.5h9M10 13.5h12', 'b', 1.4), ...sheet32(2.5, 10.5, 19, 19), ...badge32('plus', 'g')],
  },
  /** Circularity: a cell inside a loop of orange arrows. */
  'finance-icon-circularity': {
    s: [rect(5.5, 5.5, 5, 5, 'G', 'g'), ...cycle(8, 8, 5.8, 'o', 1.5, 2)],
    l: [rect(10.5, 10.5, 11, 11, 'G', 'g'), line('M10.5 14.5h11M14.5 10.5v11', 'g'), ...cycle(16, 16, 12.5, 'o', 2.6, 3.4)],
  },
  'finance-icon-avg-interest': { s: [...coins(5, 8.5, 3.5, 1.5, 3, 1.8), line('M14.5 1.5l-5 7', 'L', 1.2), circle(10, 2.5, 1.4, 'B'), circle(14, 7.5, 1.4, 'B')] },
  /** Timeline: actual periods green, forecast blue, on an axis. */
  'finance-icon-timeline': {
    s: [rect(1.5, 3.5, 6, 5, 'G', 'g'), rect(7.5, 3.5, 7, 5, 'B', 'b'), line('M4.5 3.5v5', 'g'), line('M11 3.5v5', 'b'), line('M1 11.5h14'), line('M1.5 11.5v2.5M7.5 11.5v2.5M14.5 11.5v2.5')],
    l: [
      rect(2.5, 6.5, 13, 10, 'G', 'g'), rect(15.5, 6.5, 14, 10, 'B', 'b'), line('M9 6.5v10', 'g'), line('M22.5 6.5v10', 'b'),
      line('M4.5 11.5h3M10.5 11.5h3', 'g', 1.6), line('M17.5 11.5h3M24.5 11.5h3', 'b', 1.6),
      line('M1 21.5h30', 'L', 1.5), line('M2.5 21.5v5M9 21.5v3M15.5 21.5v5M22.5 21.5v3M29.5 21.5v5'),
      path('M15.5 1.5l2.5 2.5-2.5 2.5L13 4z', 'a', 'L', J),
    ],
  },
  'finance-icon-timeline-edit': {
    s: [rect(1.5, 2.5, 5, 4, 'G', 'g'), rect(6.5, 2.5, 7, 4, 'B', 'b'), line('M1 9.5h10'), line('M1.5 9.5v2M6.5 9.5v2'), ...pencil16(0, 0)],
    l: [rect(2.5, 4.5, 10, 9, 'G', 'g'), rect(12.5, 4.5, 15, 9, 'B', 'b'), line('M7.5 4.5v9', 'g'), line('M20 4.5v9', 'b'), line('M1 18.5h20', 'L', 1.5), line('M2.5 18.5v5M12.5 18.5v5'), ...pencil32()],
  },
  'finance-icon-scenario-pick': { s: [...fork16(), circle(12, 8, 3.3, 'none', 'b', { strokeWidth: 1.2 })] },
  'finance-icon-scenarios': { s: fork16(), l: fork32() },
  'finance-icon-compare': { s: [rect(1.5, 6.5, 3, 8, 'B'), rect(4.5, 3.5, 3, 11, 'G'), rect(8.5, 4.5, 3, 10, 'B'), rect(11.5, 8.5, 3, 6, 'G'), line('M.5 14.5h15')] },
  /** Tornado: downside red, upside green, round an axis. */
  'finance-icon-tornado': {
    s: [rect(1.5, 2.5, 6, 3, 'r'), rect(7.5, 2.5, 7, 3, 'g'), rect(3.5, 6.5, 4, 3, 'r'), rect(7.5, 6.5, 5, 3, 'g'), rect(5.5, 10.5, 2, 3, 'r'), rect(7.5, 10.5, 3, 3, 'g'), line('M7.5 1v14', 'L', 1.2)],
  },
  /** Sensitivity Grid: a heat map. */
  'finance-icon-grid': {
    s: [
      rect(1.5, 1.5, 13, 13, 'P'),
      ...([['g', 'G', 'A'], ['G', 'A', 'a'], ['A', 'a', 'r']] as Paint[][]).flatMap((row, j) => row.map((p, i) => rect(2 + 4 * i, 2 + 4 * j, 4, 4, p, 'none'))),
      line('M6 1.5v13M10 1.5v13M1.5 6h13M1.5 10h13', 'P'), rect(1.5, 1.5, 13, 13, 'none'),
    ],
  },
  'bank-icon-import': { s: [...bank16(), ...mark(12, 11.5, 'down', 'g')], l: [...bank32(), circle(24, 24, 7.5, 'g', 'P', { strokeWidth: 1.5 }), line('M24 19.5v8.5M20.5 24.5l3.5 3.5 3.5-3.5', 'W', 2.4, J)] },
  'bank-icon-learn': { s: [path('M1.5 1.5h6l7 7-6 6-7-7z', 'a', 'L', J), circle(4.5, 4.5, 1.2, 'P'), sparkle(11.5, 3.5, 3, 'p'), sparkle(13.8, 8, 1.4, 'p', 'none')] },
  /** Reconcile: the ledger and the statement, matched line by line. */
  'bank-icon-reconcile': {
    s: [rect(1.5, 1.5, 5, 13, 'B'), rect(9.5, 1.5, 5, 13, 'G'), line('M3 4.5h2M3 8h2M3 11.5h2', 'b', 1.2), line('M11 4.5h2M11 8h2M11 11.5h2', 'g', 1.2), line('M6.5 4.5h3M6.5 8h3M6.5 11.5h3', 'L', 1, { strokeDasharray: '1 1', strokeLinecap: 'butt' })],
  },
  'bank-icon-duplicates': { s: [rect(4.5, 1.5, 10, 6, 'S'), rect(1.5, 4.5, 10, 6, 'P'), line('M3.5 7.5h4', 'S', 1.2), ...mark(11.5, 11.5, 'eq', 'r')] },
  'bank-icon-rules': { s: [line('M1.5 3.5h6M1.5 7h6M1.5 10.5h4', 'L', 1.4), line('M8.5 7h2', 'b', 1.2), path('M10.5 5l2 2-2 2z', 'b', 'none'), path('M8.5 9.5h3.5l3 2.5-3 2.5H8.5z', 'a', 'L', J), circle(10, 12, 0.7, 'P', 'none')] },
  /** Variance: a bridge (waterfall) chart. */
  'variance-icon': {
    s: [rect(1.5, 5.5, 2.5, 8, 'b'), rect(4.5, 2.5, 2.5, 3, 'g'), rect(7.5, 2.5, 2.5, 5, 'r'), rect(10.5, 7.5, 2.5, 6, 'b'), line('M.5 13.5h15')],
    l: [
      rect(2.5, 12.5, 5, 15, 'b'), rect(8.5, 6.5, 5, 6, 'g'), rect(14.5, 3.5, 5, 3, 'g'), rect(20.5, 3.5, 5, 10, 'r'), rect(26.5, 13.5, 4, 14, 'b'),
      line('M7.5 12.5h1M13.5 6.5h1M19.5 3.5h1M25.5 13.5h1', 'L'), line('M1 27.5h30', 'L', 1.5),
    ],
  },
  'variance-commentary-icon': { s: [bubble(1.5, 1.5, 12, 9, 'P'), line('M3.5 4.5h5M3.5 7h3', 'S'), sparkle(11.5, 9.5, 4, 'p')] },
  /** Budget: a ledger and a stack of coins. */
  'budget-icon': {
    s: [rect(1.5, 1.5, 10, 12, 'P'), rect(2, 2, 9, 2.5, 'G', 'none'), line('M1.5 4.5h10', 'g'), line('M3.5 7h6M3.5 9.5h4', 'S'), ...coins(12, 9, 3, 1.3, 3, 1.7)],
    l: [
      rect(2.5, 2.5, 20, 25, 'P'), rect(3, 3, 19, 5, 'G', 'none'), line('M2.5 8h20M9.5 8v19.5', 'g'),
      line('M4.5 12.5h3M11.5 12.5h8M4.5 16.5h3M11.5 16.5h6M4.5 20.5h3M11.5 20.5h7', 'S', 1.4),
      ...coins(23.5, 17, 6.5, 2.6, 4, 3.2),
    ],
  },
  /** Rolling Forecast: a calendar with a loop. */
  'rolling-icon': {
    s: [rect(1.5, 2.5, 13, 12, 'P', 'L', { rx: 1 }), rect(2, 3, 12, 2.5, 'b', 'none'), line('M1.5 5.5h13'), line('M4.5 1v3M11.5 1v3', 'L', 1.4), ...cycle(8, 10, 2.8, 'g', 1.2, 1.5)],
    l: [
      rect(2.5, 4.5, 27, 25, 'P', 'L', { rx: 2 }), rect(3, 5, 26, 5, 'b', 'none'), line('M2.5 10.5h27'),
      ...metal('M9 2v5M23 2v5', 2.6),
      line('M5.5 14h3M5.5 18h3M5.5 22h3M5.5 26h3', 'S', 1.6),
      ...cycle(19, 20, 6.5, 'g', 2.2, 2.6),
    ],
  },
  /** Templates: a document with a chart and a table. */
  'finance-icon-template': {
    s: [...doc16(), rect(5, 7, 1.5, 3, 'b', 'none'), rect(7.2, 5.5, 1.5, 4.5, 'g', 'none'), rect(9.4, 8, 1.5, 2, 'a', 'none'), line('M5 12h6', 'S')],
    l: [...doc32(), rect(9.5, 11.5, 3, 7, 'b'), rect(13.5, 8.5, 3, 10, 'g'), rect(17.5, 13.5, 3, 5, 'a'), line('M9 18.5h13', 'S'), rect(9.5, 21.5, 13, 5, 'G', 'g'), line('M14 21.5v5M18 21.5v5M9.5 24h13', 'g')],
  },
  'finance-icon-format-accounting': {
    s: [glyph('M6.3 5c-.4-.6-1-.9-1.8-.9-1 0-1.7.5-1.7 1.3s.7 1.1 1.7 1.3 1.8.6 1.8 1.4-.8 1.3-1.8 1.3c-.9 0-1.5-.4-1.9-1M4.5 3v8', 'L', 1.2), line('M8.5 9.5h2M12 9.5h2.5', 'L', 2.2, { strokeLinecap: 'butt' }), dbl(8, 7)],
    l: [
      rect(1.5, 4.5, 29, 23, 'P', 'L', { rx: 1.5 }),
      glyph('M13 10c-.8-1.2-2-1.8-3.6-1.8-2 0-3.4 1-3.4 2.6s1.4 2.2 3.4 2.6 3.6 1.2 3.6 2.8-1.6 2.6-3.6 2.6c-1.8 0-3-.8-3.8-2M9.5 6.5v14', 'g', 2),
      line('M16.5 16.5h3M21.5 16.5h6', 'S', 4, { strokeLinecap: 'butt' }),
      line('M15.5 22.5h13M15.5 25h13', 'g', 1.4),
    ],
  },
  'finance-icon-format-accounting-plain': { s: [line('M2 9.5h3M7 9.5h3M12 9.5h2.5', 'L', 2.2, { strokeLinecap: 'butt' }), line('M5.8 11l-.5 1', 'L'), dbl(1.5, 13)] },
  'finance-icon-format-thousands': { s: [glyph('M3.5 3v10M10.5 3L3.5 9.5M5.8 7.5L10.5 13', 'L', 1.6), line('M12 12.5h2.5', 'g', 1.6)] },
  'finance-icon-format-millions': { s: [glyph('M2 13V3l5 6 5-6v10', 'L', 1.6), line('M13 12.5h2', 'g', 1.6)] },
  'finance-icon-format-multiple': { s: [glyph('M4 6l5.5 6.5M9.5 6L4 12.5', 'b', 1.8), circle(12.5, 12, 1, 'L', 'none'), line('M2 3.5h12', 'S')] },
  'finance-icon-format-percent': { s: [circle(4.5, 4.5, 2.5, 'B'), circle(11.5, 11.5, 2.5, 'B'), line('M12.5 2.5l-9 11', 'L', 1.5), circle(14.5, 4, 0.9, 'g', 'none')] },
  'finance-icon-format-negative-parens': { s: [glyph('M4.5 2.5c-2 1.4-2.8 3.2-2.8 5.5s.8 4.1 2.8 5.5M11.5 2.5c2 1.4 2.8 3.2 2.8 5.5s-.8 4.1-2.8 5.5', 'r', 1.5), line('M6 8h4', 'L', 2.2, { strokeLinecap: 'butt' })] },
  'finance-icon-presets': { s: [rect(1.5, 1.5, 13, 3.5, 'B'), rect(1.5, 6.5, 13, 3.5, 'G'), rect(1.5, 11.5, 13, 3.5, 'A'), line('M3.5 3.2h4', 'b', 1.2), line('M3.5 8.2h6', 'g', 1.2), line('M3.5 13.2h3', 'a', 1.2)] },
  /** Presentation Style: an easel with a chart. */
  'finance-icon-presentation': {
    s: [rect(1.5, 1.5, 13, 9, 'P'), rect(3.5, 6.5, 2, 3, 'b', 'none'), rect(6.5, 4.5, 2, 5, 'g', 'none'), rect(9.5, 5.5, 2, 4, 'a', 'none'), line('M5 10.5l-2 4.5M11 10.5l2 4.5M8 10.5v3', 'L', 1.2)],
  },
}

// ------------------------------------------------------------------ Review

const REVIEW: Record<string, IconArt> = {
  /** Check Accessibility: the accessibility figure, a tick. */
  'a11y-check-icon': {
    s: [circle(8, 8, 6.5, 'b'), circle(8, 4.6, 1.2, 'W', 'none'), line('M4.5 6.8h7M8 6.8v3l-2 3M8 9.8l2 3', 'W', 1.3, J)],
    l: [circle(14, 14, 12, 'b', 'L', { strokeWidth: 1.2 }), circle(14, 7.5, 2.2, 'W', 'none'), line('M7.5 11.5h13M14 11.5v6l-4 6M14 17.5l4 6', 'W', 2.4, J), ...badge32('check', 'g')],
  },
  'wb-comment-add-icon': {
    s: [bubble(1.5, 1.5, 12, 9, 'A'), line('M3.5 4.5h6M3.5 7h4', 'a', 1.2), ...badge16('plus', 'g')],
    l: [bubble(2.5, 3.5, 24, 17, 'A', 2), line('M6.5 8.5h14M6.5 12.5h10M6.5 16.5h6', 'a', 1.8), ...badge32('plus', 'g')],
  },
  'wb-comment-show-icon': {
    s: [bubble(1.5, 1.5, 10, 7, 'B'), path('M5.5 6.5h9v6h-1.5v2l-2-2H5.5z', 'A', 'L', J), line('M7.5 9h5', 'a', 1.2)],
    l: [bubble(2.5, 2.5, 20, 14, 'B', 2), line('M6 7h12M6 10.5h8', 'b', 1.6), path('M10.5 12.5h19v12h-3v4.5l-4.5-4.5H10.5z', 'A', 'L', J), line('M14 17h12M14 20.5h8', 'a', 1.8)],
  },
  /** Protect Sheet: a worksheet with its tab, padlocked. */
  'wb-lock-icon': {
    s: [...sheet16(1.5, 1.5, 11, 10), path('M2.5 11.5h5l-1 2.5h-3z', 'G', 'L', J), circle(11.5, 11.5, 4.5, 'P', 'none'), ...padlock16(8, 10)],
    l: [...sheet32(2.5, 3.5, 22, 20), path('M3.5 23.5h10l-1.5 4.5H5z', 'G', 'L', J), rect(14, 13, 16, 18, 'P', 'none', { rx: 2 }), ...padlock32(15.5, 18.5)],
  },
  /** Protect Workbook: a green book, padlocked. */
  'wb-book-lock-icon': {
    s: [path('M2.5 1.5h8l1 1v10h-9z', 'g', 'L', J), rect(2.5, 11, 9, 2.5, 'P'), line('M4.5 4.5h5', 'W', 1.2), circle(11.5, 11.5, 4.5, 'P', 'none'), ...padlock16(8, 10)],
    l: [
      path('M3.5 2.5h17l2 2v19h-19z', 'g', 'L', J), rect(3.5, 23.5, 19, 5, 'P'), line('M5 26h16', 'S'), rect(7.5, 6.5, 11, 5, 'G', 'none', { rx: 0.5 }), line('M9.5 9h7', 'g', 1.4),
      rect(14, 13, 16, 18, 'P', 'none', { rx: 2 }), ...padlock32(15.5, 18.5),
    ],
  },
  /** Allow Edit Ranges: a blue range on the grid, a pencil. */
  'wb-ranges-icon': { s: [...cells16(rect(5.5, 5.5, 5, 5, 'B', 'none')), rect(5.5, 5.5, 5, 5, 'none', 'b', { strokeWidth: 1.6 }), ...pencil16(0, 0)] },
  'wb-cell-lock-icon': { s: [rect(1.5, 1.5, 8, 7, 'G', 'g', { strokeDasharray: '2 1', strokeLinecap: 'butt' }), circle(11.5, 11.5, 4.5, 'P', 'none'), ...padlock16(8, 9.5)] },
  /** Compare Workbooks: two sheets split down the middle, one difference in red. */
  'compare-workbooks-icon': {
    s: [rect(1.5, 2.5, 6, 11, 'P'), rect(8.5, 2.5, 6, 11, 'P'), line('M3 5.5h3M3 8h3M3 10.5h3M10 5.5h3M10 10.5h3', 'g', 1.2), line('M10 8h3', 'r', 1.6), line('M8 .5v15', 'L', 1, { strokeDasharray: '1.5 1' })],
    l: [
      rect(2.5, 4.5, 12, 23, 'P'), rect(3, 5, 11, 3.5, 'G', 'none'), line('M2.5 8.5h12', 'g'),
      rect(17.5, 4.5, 12, 23, 'P'), rect(18, 5, 11, 3.5, 'G', 'none'), line('M17.5 8.5h12', 'g'),
      line('M5 12.5h7M5 16.5h7M5 20.5h7M5 24.5h5M20 12.5h7M20 20.5h7M20 24.5h5', 'S', 1.6), rect(19.5, 15, 8, 3, 'r', 'none'),
      line('M16 1v30', 'L', 1, { strokeDasharray: '2 1.5' }),
    ],
  },
  /** Spreadsheet Tests: a checklist on a clipboard. */
  'checks-tests-icon': {
    s: [...clipboard16(), rect(4, 4.5, 7, 8.5, 'P', 'none'), line('M4.7 6.8l1 1 1.6-1.7M4.7 10.3l1 1 1.6-1.7', 'g', 1.2, J), line('M8.5 7h2M8.5 10.5h2', 'S', 1.2)],
    l: [...clipboard32(), rect(8, 9, 12, 17, 'P', 'none'), line('M9.5 13l2 2 3-3.5M9.5 20l2 2 3-3.5', 'g', 2, J), line('M16 13.5h2.5M16 20.5h2.5', 'S', 1.6), circle(24, 24, 6.5, 'P', 'none'), ...mark(24, 24, 'check', 'g', 1.6)],
  },
  /** Share: two people, a green arrow. */
  'collab-share-icon': {
    s: [...person16(10.5, 5, 0.8, 't'), ...person16(5.5, 8, 1, 'b'), ...mark(12, 12, 'right', 'g')],
    l: [...person16(20, 10, 1.6, 't'), ...person16(11, 15, 2, 'b'), ...badge32('arrow', 'g')],
  },
  'collab-open-shared-icon': {
    s: [...folder16(), circle(11.5, 11.5, 4, 'P', 'none'), ...person16(11.5, 11.5, 0.62, 't')],
    l: [path('M2.5 27.5v-22h9l3 3h14v19z', 'a', 'L', J), path('M2.5 27.5v-16h26v16z', 'A', 'L', J), circle(23, 22, 8, 'P', 'none'), ...person16(23, 22.5, 1.25, 't')],
  },
  /** Cell History: a cell and a clock. */
  'history-cell-icon': {
    s: [rect(1.5, 1.5, 10, 7, 'G', 'g'), line('M3.5 5h5', 'g', 1.4), halo(11, 11, 4.7), ...clock(11, 11, 4)],
    l: [...cells32(2.5, 2.5, 22, 16, [9.5, 17.5], [10.5], rect(10, 11, 7, 7, 'G', 'none')), rect(9.5, 10.5, 8, 8, 'none', 'g', { strokeWidth: 2 }), halo(22, 22, 9), ...clock(22, 22, 8, 2)],
  },
  /** Show Changes: a page whose lines are added (green) and removed (red). */
  'history-changes-icon': {
    s: [...doc16(), line('M5.5 6.5h5', 'S'), line('M5.5 8.7h5', 'g', 1.6), line('M5.5 10.9h5', 'r', 1.6), line('M5.5 13h3', 'S')],
    l: [
      ...doc32(), line('M10.5 11.5h11M10.5 26.5h7', 'S', 1.6),
      rect(7.5, 14.5, 17, 4, 'G', 'none'), line('M10.5 16.5h11', 'g', 1.6), line('M8.5 16.5h1', 'g', 1.2),
      rect(7.5, 19.5, 17, 4, 'A', 'none'), line('M10.5 21.5h11', 'r', 1.6), line('M8.5 21.5h1', 'r', 1.2),
    ],
  },
  /** Undo History: a list, a blue undo arrow. */
  'undo-history-icon': {
    s: [rect(5.5, 1.5, 9, 13, 'P'), line('M7.5 4.5h5M7.5 8h5M7.5 11.5h3', 'S', 1.2), line('M4 3.5a3 3 0 0 0 0 6h2.5', 'b', 1.5), path('M7.5 9.5L5 7.3v4.4z', 'b', 'none')],
    l: [rect(11.5, 2.5, 18, 27, 'P'), rect(12, 9, 17, 4, 'B', 'none'), line('M14.5 6.5h11M14.5 15.5h11M14.5 20h8M14.5 24.5h9', 'S', 1.6), line('M14.5 11h11', 'b', 1.6), line('M9 6.5a6 6 0 0 0 0 12h5', 'b', 2.6), path('M17 18.5l-5-4.2v8.4z', 'b', 'none')],
  },
  'branches-new-icon': { s: [...branch16(), ...mark(11.5, 11.5, 'plus', 'g')], l: [...branch32(), ...badge32('plus', 'g')] },
  'branches-switch-icon': {
    s: [...branch16('b'), line('M8.5 13h5M12 11.5l1.5 1.5-1.5 1.5', 'g', 1.2, J)],
    l: [...branch32('b'), line('M16.5 21.5h11M24.5 18.5l3 3-3 3M27.5 27.5h-11M19.5 24.5l-3 3 3 3', 'g', 1.8, J)],
  },
  'branches-compare-icon': { s: [...branch16(), rect(9.5, 8.5, 5, 6, 'P'), rect(10, 9, 2, 5, 'B', 'none'), line('M12 8.5v6')] },
  'branches-merge-icon': { s: [line('M4.5 2.5v11', 'L', 1.4), line('M11.5 3.5c0 4.5-7 3.5-7 8', 'g', 1.4), circle(4.5, 3, 1.8, 'P'), circle(11.5, 3.5, 1.8, 'g'), circle(4.5, 13, 1.8, 'B')] },
  'branches-manage-icon': { s: [...branch16(), halo(11.5, 11.5, 4.6), ...cog(11.5, 11.5, 4, 2.9, 7)] },
  /** Sign Off: a signed page, a green seal. */
  'audit-signoff-icon': {
    s: [...doc16(), line('M5 9.5c1-2 1.5-2 1.5-.5s.8 1.3 1.8-.4', 'b', 1.1), line('M5 11.5h4', 'S'), ...badge16('check', 'g')],
    l: [...doc32(), line('M10.5 9.5h9M10.5 13h7', 'S', 1.6), line('M9.5 20c2-4.5 3.5-4.5 3.5-1s2 3 4-1', 'b', 1.8), line('M9.5 23.5h8', 'S'), circle(24, 24, 7.5, 'g', 'P', { strokeWidth: 1.5 }), circle(24, 24, 5.4, 'none', 'W', { strokeWidth: 0.8, strokeDasharray: '1 1' }), line('M21 24.3l2.2 2.2 4-4.3', 'W', 2.2, J)],
  },
  /** Audit Trail: a time line of entries. */
  'audit-trail-icon': {
    s: [line('M3.5 2v12', 'S', 1.4), circle(3.5, 3.5, 1.6, 'b'), circle(3.5, 8, 1.6, 'g'), circle(3.5, 12.5, 1.6, 'a'), line('M6.5 3.5h8M6.5 8h6M6.5 12.5h7', 'L', 1.4)],
    l: [
      line('M6.5 4v24', 'S', 2), rect(10.5, 3.5, 19, 6, 'B'), rect(10.5, 13.5, 19, 6, 'G'), rect(10.5, 23.5, 19, 6, 'A'),
      line('M13 6.5h11', 'b', 1.6), line('M13 16.5h8', 'g', 1.6), line('M13 26.5h10', 'a', 1.6),
      circle(6.5, 6.5, 3, 'b'), circle(6.5, 16.5, 3, 'g'), circle(6.5, 26.5, 3, 'a'),
    ],
  },
}

// ------------------------------------------------------------------ Developer

const DEV: Record<string, IconArt> = {
  /** Properties: sliders. */
  'objects-format-icon': {
    s: [rect(1.5, 1.5, 13, 13, 'P', 'L', { rx: 1 }), line('M3.5 5h9M3.5 8h9M3.5 11h9', 'S', 1.2), circle(9.5, 5, 1.5, 'b'), circle(5.5, 8, 1.5, 'g'), circle(10.5, 11, 1.5, 'a')],
    l: [...win(2.5, 2.5, 27, 27, 'b', 5), line('M6.5 12.5h19M6.5 18.5h19M6.5 24.5h19', 'S', 2), circle(19.5, 12.5, 2.8, 'b'), circle(10.5, 18.5, 2.8, 'g'), circle(22.5, 24.5, 2.8, 'a')],
  },
  /** Scripts: a code window. */
  'scripts-editor-icon': {
    s: [...win(1.5, 2.5, 13, 11), line('M5.3 7.5l-2 2 2 2M10.7 7.5l2 2-2 2', 'b', 1.2, J), line('M8.8 7L7.2 12', 'g', 1.2)],
    l: [
      ...win(1.5, 3.5, 29, 25, 'b', 5), circle(4.5, 6, 0.9, 'W', 'none'), circle(7.5, 6, 0.9, 'W', 'none'),
      rect(2, 9, 4.5, 19, 'S', 'none'), line('M6.5 8.5v20'),
      line('M13 13.5l-4 4 4 4M23.5 13.5l4 4-4 4', 'b', 2, J), line('M19.8 12l-3.6 11', 'g', 2),
    ],
  },
  'scripts-run-icon': {
    s: [...win(1.5, 1.5, 12, 10), line('M4.5 5.5L3 7l1.5 1.5M8.5 5.5L10 7 8.5 8.5', 'b', 1.1, J), circle(11.5, 11.5, 4, 'g', 'P'), path('M10.2 9.5l3.4 2-3.4 2z', 'W', 'none')],
    l: [...win(1.5, 2.5, 24, 20, 'b', 4.5), line('M8 11l-3 3 3 3M14 11l3 3-3 3', 'b', 1.8, J), circle(23.5, 23.5, 7.5, 'g', 'P', { strokeWidth: 1.5 }), path('M21 19.5l7 4-7 4z', 'W', 'none', J)],
  },
  'scripts-record-icon': { s: [circle(8, 8, 6.5, 'P'), circle(8, 8, 4, 'r', 'none')] },
  'scripts-stop-icon': { s: [circle(8, 8, 6.5, 'P'), rect(5.5, 5.5, 5, 5, 'b', 'none', { rx: 0.6 })] },
  /** Relative References: an offset from one cell to another. */
  'scripts-relative-icon': { s: [...cells16(rect(2, 2, 3.5, 3.5, 'G', 'none'), rect(10.5, 10.5, 3.5, 3.5, 'B', 'none')), line('M4 4l7 7M11 8.2V11H8.2', 'b', 1.4, J)] },
  /** Macros: a terminal. */
  'scripts-macros-icon': {
    s: [...win(1.5, 2.5, 13, 11, 'S'), line('M4 7l2 1.8L4 10.6', 'g', 1.4, J), line('M7.5 11h4', 'b', 1.4)],
    l: [
      ...win(1.5, 3.5, 29, 25, 'S', 5), circle(5, 6, 0.9, 'r', 'none'), circle(8, 6, 0.9, 'a', 'none'), circle(11, 6, 0.9, 'g', 'none'),
      line('M6 13l4 3.5L6 20', 'g', 2.2, J), line('M13 20.5h8', 'b', 2.2), line('M6 25h18', 'S', 1.4),
    ],
  },
  /** Plugins: puzzle pieces. */
  'plugins-manager-icon': {
    s: [path('M2.5 5.5h3a1.8 1.8 0 1 1 3.6 0h3v3a1.8 1.8 0 1 1 0 3.6v2.4h-9.6z', 't', 'L', J)],
    l: [path('M16 2.5h12.5V15H24a3 3 0 1 0-5 0h-3z', 'B', 'L', J), path('M2.5 10.5h6a3.5 3.5 0 1 1 7 0h6v6a3.5 3.5 0 1 1 0 7v5.5h-19z', 't', 'L', J)],
  },
}

// ------------------------------------------------------------------ Help

const HELP: Record<string, IconArt> = {
  /** Command Palette: a search field over a list, one row chosen. */
  'wb-palette-icon': {
    s: [rect(1.5, 1.5, 13, 13, 'P', 'L', { rx: 1 }), rect(3.5, 3.5, 9, 2.5, 'B', 'b'), rect(2, 8, 12, 2.5, 'G', 'none'), line('M3.5 9.25h6', 'g', 1.2), line('M3.5 12.5h5', 'S', 1.2)],
    l: [
      rect(1.5, 2.5, 29, 27, 'P', 'L', { rx: 2 }), rect(4.5, 5.5, 23, 6, 'B', 'b', { rx: 1 }), line('M7 7l2 1.5L7 10', 'b', 1.4, J), line('M11 8.5h7', 'b', 1.4),
      rect(2, 14, 28, 5, 'G', 'none'), line('M6 16.5h14', 'g', 2), line('M6 22.5h12M6 26h9', 'S', 2),
    ],
  },
  'wb-keyboard-icon': {
    s: [
      rect(0.5, 3.5, 15, 9, 'S', 'L', { rx: 1.2 }),
      ...[2, 4.5, 7, 9.5, 12].map((x) => rect(x, 5, 1.6, 1.6, 'P', 'none', { rx: 0.3 })),
      ...[3, 5.5, 8, 10.5].map((x) => rect(x, 7.4, 1.6, 1.6, 'P', 'none', { rx: 0.3 })),
      rect(4.5, 9.8, 7, 1.4, 'P', 'none', { rx: 0.3 }), rect(13, 7.4, 1.4, 1.6, 'b', 'none', { rx: 0.3 }),
    ],
    l: [
      rect(1.5, 7.5, 29, 18, 'S', 'L', { rx: 2.5 }),
      ...[4, 8.5, 13, 17.5, 22, 26.5].map((x) => rect(x, 10.5, 3, 3, 'P', 'none', { rx: 0.6 })),
      ...[6, 10.5, 15, 19.5].map((x) => rect(x, 15, 3, 3, 'P', 'none', { rx: 0.6 })),
      rect(24, 15, 4, 3, 'b', 'none', { rx: 0.6 }), rect(8.5, 19.5, 15, 3, 'P', 'none', { rx: 0.6 }),
    ],
  },
  /** Version History: a page and a clock turning back. */
  'wb-history-icon': {
    s: [...doc16(), line('M5.5 5.5h3', 'S'), halo(10.5, 10.5, 5), ...clock(10.5, 10.5, 4.2)],
    l: [...doc32(), line('M10.5 9.5h8M10.5 13h6', 'S', 1.6), halo(21, 21, 10), ...clock(21, 21, 8.5, 2), line('M11.6 15.8a10.3 10.3 0 0 1 3.6-3.5', 'b', 2), path('M10.3 20.6l.1-5.8 4.6 3z', 'b', 'none')],
  },
  /** Backup: a database drum, a green refresh. */
  'wb-backup-icon': {
    s: [...drum16('B'), ...refreshMark(11.5, 11.5, 'g')],
    l: [
      path('M3.5 6.5v18c0 2.2 4 4 9 4s9-1.8 9-4v-18', 'B'), ellipse(12.5, 6.5, 9, 4), line('M3.5 12.5c0 2.2 4 4 9 4s9-1.8 9-4M3.5 18.5c0 2.2 4 4 9 4s9-1.8 9-4', 'b'),
      circle(23, 22.5, 8, 'P', 'L', { strokeWidth: 1.2 }), ...cycle(23, 22.5, 4.8, 'g', 2.2, 2.6),
    ],
  },
  /** Report a Problem: a page and a red warning. */
  'diagnostics-report-icon': {
    s: [...doc16(), line('M5.5 6.5h5M5.5 8.5h3', 'S'), path('M11.5 7.5l4 7h-8z', 'r', 'L', J), line('M11.5 9.8v2', 'W', 1.2), circle(11.5, 13.3, 0.6, 'W', 'none')],
    l: [...doc32(), line('M10.5 10.5h11M10.5 14h8', 'S', 1.6), path('M23 14.5l8 14.5H15z', 'r', 'L', J), line('M23 19v5', 'W', 2.2), circle(23, 26.6, 1.2, 'W', 'none')],
  },
  /** Error Log: a list, each entry with its level. */
  'diagnostics-log-icon': {
    s: [rect(1.5, 1.5, 13, 13, 'P', 'L', { rx: 1 }), circle(4.5, 4.5, 1.3, 'r', 'none'), circle(4.5, 8, 1.3, 'a', 'none'), circle(4.5, 11.5, 1.3, 'S', 'none'), line('M7 4.5h5.5M7 8h4M7 11.5h5', 'S', 1.2)],
    l: [
      rect(2.5, 2.5, 27, 27, 'P', 'L', { rx: 2 }), rect(3, 3, 26, 5, 'S', 'none'), line('M2.5 8.5h27'),
      circle(8, 13, 2.3, 'r'), circle(8, 19, 2.3, 'a'), circle(8, 25, 2.3, 'S'),
      line('M13 13h12M13 19h9M13 25h11', 'S', 1.8),
    ],
  },
  /** Help group: a question mark. */
  'group-help': {
    s: [circle(8, 8, 6.5, 'b'), line('M6 6.2a2 2 0 1 1 2.6 1.9c-.4.2-.6.5-.6.9v.8', 'W', 1.6), circle(8, 11.8, 0.9, 'W', 'none')],
    l: [circle(16, 16, 13, 'b', 'L', { strokeWidth: 1.2 }), line('M11.5 12.2a4.5 4.5 0 1 1 5.8 4.3c-.9.4-1.3 1.1-1.3 2v1.7', 'W', 3), circle(16, 24, 1.9, 'W', 'none')],
  },
  /** Support group: a lifebuoy. */
  'group-support': { s: lifebuoy(8, 8, 6.5), l: lifebuoy(16, 16, 13.5, 1.2) },
}

// ------------------------------------------------------------------ the app's own icons (were line drawings in extra-icons.ts)

const EXTRA: Record<string, IconArt> = {
  'sheet-data-import-icon': { s: [...drum16('B'), ...mark(12, 11.5, 'down', 'g')] },
  'bigsheet-open-icon': { s: [...folder16(), ...sheet16(6.5, 7.5, 8, 7)] },
  'bigsheet-convert-icon': { s: [...drum16('B'), rect(7, 7, 8.5, 8.5, 'P', 'none'), ...sheet16(7.5, 7.5, 7.5, 7)] },
  'bigsheet-export-icon': { s: [...doc16(), line('M5.5 6.5h5M5.5 8.5h5M7.5 6.5v4', 'S'), path('M8.5 10h3V8l3.8 3.5-3.8 3.5v-2h-3z', 'o', 'L', J)] },
  'sheet-data-pivot-refresh-icon': { s: [...cells16(rect(2, 2, 12, 3.5, 'G', 'none'), rect(2, 5.5, 3.5, 8.5, 'G', 'none')), ...refreshMark(11.5, 11.5, 'b')] },
  'sheet-data-calc-field-icon': { s: [...cells16(rect(10.5, 2, 3.5, 12, 'B', 'none')), rect(10.5, 1.5, 4, 13, 'none', 'b'), halo(5, 9, 3.8), glyph('M3.5 12l1.1-5.5c.2-.9.7-1.2 1.5-1M3 8h2.8', 'b', 1.2)] },
  'sheet-data-calc-item-icon': { s: [...cells16(rect(2, 10.5, 12, 3.5, 'B', 'none')), rect(1.5, 10.5, 13, 4, 'none', 'b'), halo(8, 5.5, 3.5), glyph('M6.8 8.5l.9-4.5c.2-.8.6-1 1.3-.9M6.4 5.3h2.4', 'b', 1.2)] },
  'sheet-data-auto-refresh-icon': { s: [...cells16(rect(2, 2, 12, 3.5, 'G', 'none'), rect(2, 5.5, 3.5, 8.5, 'G', 'none')), ...refreshMark(11.5, 11.5, 'g'), path('M3.3 6.7L1.8 9.8h1.5l-.6 2.4 2.1-3.3H3.4l1.1-2.2z', 'a', 'L', { ...J, strokeWidth: 0.6 })] },
  'query-icon-refresh': { s: [line('M1.5 3.5h10M1.5 6.5h8M1.5 9.5h5M1.5 12.5h3', 'L', 1.4), ...refreshMark(11.5, 11.5, 'g')] },
  'sheet-tools-icon-flash-preview': { s: [path('M7.5 .8L2.5 8.5h3.4L4.5 15l6-8.5H7L8.6.8z', 'a', 'L', J), ...eye(11.5, 11.5, 0.55)] },
  'print-pdf-icon': {
    s: [...doc16(), rect(1.5, 8.5, 9, 5, 'r', 'L', { rx: 0.5 }), line('M3.5 12.2V9.8h.9a.75.75 0 0 1 0 1.5h-.9M6 9.8v2.4h.5a1.2 1.2 0 0 0 0-2.4zM8.5 12.2V9.8h1.3M8.5 11h1', 'W', 0.8)],
    l: [...doc32(), line('M10.5 8.5h9M10.5 12h11', 'S', 1.6), rect(2.5, 15.5, 19, 11, 'r', 'L', { rx: 1 }), line('M6 24v-6h2a1.8 1.8 0 0 1 0 3.6H6M11.5 18v6h1.2a3 3 0 0 0 0-6zM17 24v-6h3M17 21h2.5', 'W', 1.6, J)],
  },
  'linked-selector-icon': { s: [rect(1.5, 2.5, 13, 11, 'P', 'L', { rx: 1 }), rect(2, 6, 12, 3, 'B', 'none'), line('M7 4.5h5M7 10.5h5M3.5 4.5h1M3.5 10.5h1', 'S', 1.2), line('M7 7.5h5', 'b', 1.2), line('M3 7.6l1 1 1.7-2', 'b', 1.1, J)] },
  'suggest-totals-icon': {
    s: [rect(1.5, 1.5, 13, 13, 'P'), rect(2, 10.5, 12, 3.5, 'G', 'none'), line('M1.5 5.5h13M8 1.5v9', 'S'), line('M1.5 10.5h13', 'g', 1.2), line('M4 12.5h2M10 12.5h2.5', 'g', 1.4), line('M6.5 2.8h-3l2 2-2 2h3', 'b', 1, J), rect(1.5, 1.5, 13, 13, 'none')],
  },
}

// ------------------------------------------------------------------ right-click menus (16 px)

const adjustWidth: Shape[] = [rect(1.5, 3.5, 13, 9, 'P'), rect(2, 4, 12, 2.5, 'G', 'none'), line('M1.5 6.5h13', 'g'), line('M8 1.5v13', 'b', 1.6), line('M2.5 10h3M4.2 8.5 5.7 10l-1.5 1.5M13.5 10h-3M11.8 8.5 10.3 10l1.5 1.5', 'g', 1.1, J)]
const autoWidth: Shape[] = [rect(1.5, 3.5, 13, 9, 'P'), line('M4 8h8', 'S', 1.6), line('M1.5 3.5v9M14.5 3.5v9', 'b', 1.6), line('M3 1.5h10M3 14.5h10', 'g', 1, { strokeDasharray: '2 1' })]
/** Mirrored across the diagonal: the column picture becomes the row one. */
const swap = (shapes: Shape[]): Shape[] => [group({ transform: 'matrix(0 1 1 0 0 0)' }, ...shapes)]
const shiftCell = (removed: boolean, arrow: string): Shape[] => [...cells16(band(5.5, 5.5, 5, 5, removed)), ...(removed ? [line('M7 7l2 2M9 7l-2 2', 'r', 1.2)] : []), line(arrow, 'b', 1.3, J)]

const MENU: Record<string, IconArt> = {
  CopyDoubleIcon: { s: [path('M6.5 1.5h5.2l2.8 2.8v7.2h-8z', 'B', 'L', J), path('M1.5 4.5h5.2l2.8 2.8v7.2h-8z', 'P', 'L', J), path('M6.5 4.5v3h3', 'S', 'L', J), line('M3.5 9.5h4M3.5 11.5h4', 'b')] },
  CutIcon: { s: [...metal('M5 1.5l5.2 8.3', 3, 'P'), ...metal('M11 1.5L5.8 9.8', 3, 'P'), circle(4.5, 12, 2.5, 'r'), circle(4.5, 12, 1, 'P'), circle(11.5, 12, 2.5, 'r'), circle(11.5, 12, 1, 'P')] },
  PasteSpecialDoubleIcon: { s: [...clipboard16(), path('M6.5 5.5h5l2.5 2.5v6.5h-7.5z', 'P', 'L', J), line('M8.5 9.5h3.5M8.5 11.5h3.5', 'b')] },
  ConvertToNumberIcon: { s: [rect(1.5, 2.5, 13, 11, 'P'), fill('M2 3h3.5L2 6.5z', 'g'), line('M5.5 6.2L7 5v6', 'b', 1.3, J), line('M9.2 6.3c.3-.8.9-1.3 1.7-1.3.9 0 1.6.6 1.6 1.5 0 1.5-3.3 2.6-3.3 4.5h3.4', 'b', 1.3, J)] },
  InsertCommentDoubleIcon: { s: [bubble(1.5, 1.5, 12, 9, 'A'), line('M3.5 4.5h6M3.5 7h4', 'a', 1.2), ...badge16('plus', 'g')] },
  AddNoteIcon: { s: [...note16(), ...badge16('plus', 'g')] },
  DeleteNoteIcon: { s: [...note16(), ...badge16('cross', 'r')] },
  HideNoteIcon: { s: [...note16(), line('M2 14L14 2', 'P', 3.2), line('M2 14L14 2', 'r', 1.4)] },
  DownloadImageIcon: { s: [rect(1.5, 2.5, 12, 10, 'B'), path('M2 12l3.5-4 2.5 2.5 2-2 3.5 3.5z', 'g', 'none'), circle(10, 5.5, 1.3, 'a', 'none'), ...mark(12, 12, 'down', 'g')] },
  LockIcon: { s: [...metal('M5.5 7.5v-2a2.5 2.5 0 0 1 5 0v2', 2.6), rect(3.5, 7.5, 9, 7, 'a', 'L', { rx: 1 }), rect(4.5, 8.5, 7, 1.3, 'A', 'none'), circle(8, 11, 1, 'L', 'none'), fill('M7.5 11.2h1l.3 2h-1.6z', 'L')] },
  InsertDoubleIcon: { s: [...cells16(), ...badge16('plus', 'g')] },
  ReduceDoubleIcon: { s: [...cells16(), ...badge16('cross', 'r')] },
  InsertRowAboveDoubleIcon: { s: [...cells16(band(1.5, 1.5, 13, 4)), ...mark(11.5, 4, 'plus', 'g')] },
  InsertRowBelowDoubleIcon: { s: [...cells16(band(1.5, 10.5, 13, 4)), ...mark(11.5, 12, 'plus', 'g')] },
  LeftInsertColumnDoubleIcon: { s: [...cells16(band(1.5, 1.5, 4, 13)), ...mark(4, 11.5, 'plus', 'g')] },
  RightInsertColumnDoubleIcon: { s: [...cells16(band(10.5, 1.5, 4, 13)), ...mark(12, 11.5, 'plus', 'g')] },
  DeleteRowDoubleIcon: { s: [...cells16(band(1.5, 5.5, 13, 5, true)), ...mark(11.5, 8, 'cross', 'r')] },
  DeleteColumnDoubleIcon: { s: [...cells16(band(5.5, 1.5, 5, 13, true)), ...mark(8, 11.5, 'cross', 'r')] },
  InsertCellShiftRightDoubleIcon: { s: shiftCell(false, 'M10.5 8h3.2M12.2 6.5 13.7 8l-1.5 1.5') },
  InsertCellDownDoubleIcon: { s: shiftCell(false, 'M8 10.5v3.2M6.5 12.2 8 13.7l1.5-1.5') },
  DeleteCellShiftLeftDoubleIcon: { s: shiftCell(true, 'M14 8h-3.2M12.3 6.5 10.8 8l1.5 1.5') },
  DeleteCellShiftUpDoubleIcon: { s: shiftCell(true, 'M8 14v-3.2M6.5 12.3 8 10.8l1.5 1.5') },
  HideDoubleIcon: { s: eye(8, 8, 1, true) },
  EyeIcon: { s: eye(8, 8, 1) },
  AdjustWidthDoubleIcon: { s: adjustWidth },
  AutoWidthDoubleIcon: { s: autoWidth },
  AdjustHeightDoubleIcon: { s: swap(adjustWidth) },
  AutoHeightDoubleIcon: { s: swap(autoWidth) },
  AscendingIcon: { s: sortBars(true) },
  DescendingIcon: { s: sortBars(false) },
  ExpandAscendingIcon: { s: sortBars(true, true) },
  ExpandDescendingIcon: { s: sortBars(false, true) },
  CustomSortIcon: { s: [...sortBars(true), halo(12, 12, 4.4), ...cog(12, 12, 3.8, 2.7, 7)] },
  GroupIcon: { s: [rect(1.5, 1.5, 13, 13, 'none', 'b', { strokeDasharray: '2 1.5', strokeLinecap: 'butt' }), rect(3.5, 3.5, 6, 5, 'B'), circle(10.5, 10.5, 3, 'G')] },
  UngroupIcon: { s: [rect(1.5, 1.5, 7, 6, 'B'), rect(0.5, 0.5, 9, 8, 'none', 'S', { strokeDasharray: '1.5 1', strokeLinecap: 'butt' }), circle(11.5, 11.5, 3, 'G')] },
  TopmostIcon: { s: order(true, true) },
  MoveUpIcon: { s: order(true, false) },
  BottomIcon: { s: order(false, true) },
  MoveDownIcon: { s: order(false, false) },
}

export const ART_TABS_B: Record<string, IconArt> = { ...MENU, ...EXTRA, ...VIEW, ...FIN, ...REVIEW, ...DEV, ...HELP }
