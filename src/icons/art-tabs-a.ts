/**
 * Icon drawings for the ribbon's Insert, Page Layout, Formulas and Data tabs (see art.ts for the
 * style and colour meanings: green sheets and cells, blue documents, links and info, red delete
 * and errors, amber folders, styles, highlights and chart accents, purple AI).
 *
 * Every key is the icon name a ribbon button on those tabs asks for (Univer's own, e.g.
 * FunctionIcon, or the app's, e.g. print-margins-icon); `l` is the 32 px drawing for large
 * buttons and the folded-group buttons ("Charts ▾").
 */
import {
  brush16, circle, doc16, doc32, drum16, fill, folderOpen16, funnel16, gear16, group, line, magnifier16, magnifier32, path, pencil16, rect, sheet16, sheet32, sparkle,
  type IconArt, type Paint, type Shape,
} from './kit'

// ------------------------------------------------------------------ local building blocks

const R = { strokeLinejoin: 'round' } as const
const BUTT = { strokeLinecap: 'butt' } as const

/** An arrowhead (filled triangle) whose tip is at (x, y), pointing at `angle` degrees (0 = right, 90 = down). */
export const tip = (x: number, y: number, angle: number, s = 2.4, paint: Paint = 'b'): Shape =>
  group({ transform: `translate(${x} ${y}) rotate(${angle})` }, fill(`M0 0L${-s} ${-s * 0.75}V${s * 0.75}z`, paint))

/** A table: frame, tinted header row, grid lines (nc columns, nr rows including the header). */
export const table = (x: number, y: number, w: number, h: number, nc: number, nr: number, o: { head?: Paint; body?: Paint; col?: Paint; band?: boolean } = {}): Shape[] => {
  const xs = Array.from({ length: nc - 1 }, (_, i) => x + Math.round(((i + 1) * w) / nc))
  const ys = Array.from({ length: nr - 1 }, (_, j) => y + Math.round(((j + 1) * h) / nr))
  const out: Shape[] = [rect(x, y, w, h, o.body ?? 'P', 'none')]
  if (o.band) ys.slice(1).forEach((yy, j) => { if (j % 2 === 0) out.push(rect(x + 0.5, yy, w - 1, (ys[j + 2] ?? y + h) - yy, 'G', 'none')) })
  if (o.col) out.push(rect(x + 0.5, ys[0], xs[0] - x - 0.5, y + h - ys[0], o.col, 'none'))
  out.push(rect(x + 0.5, y + 0.5, w - 1, ys[0] - y - 0.5, o.head ?? 'G', 'none'))
  out.push(line(xs.map((xx) => `M${xx} ${y}v${h}`).join('') + ys.slice(1).map((yy) => `M${x} ${yy}h${w}`).join(''), 'S'))
  out.push(line(`M${x} ${ys[0]}h${w}`, 'g'))
  out.push(rect(x, y, w, h, 'none', 'L'))
  return out
}

/** A page with a folded corner at (x, y), w × h, fold f. */
export const page = (x: number, y: number, w: number, h: number, f = 3, paint: Paint = 'P'): Shape[] => [
  path(`M${x} ${y}h${w - f}l${f} ${f}v${h - f}h${-w}z`, paint, 'L', R),
  path(`M${x + w - f} ${y}v${f}h${f}z`, 'S', 'L', R),
]

/** Glyphs for round badges, drawn around (0, 0) for a radius of 3.8 and scaled to the badge. */
const GLYPHS = {
  plus: 'M0 -2.2v4.4M-2.2 0h4.4',
  minus: 'M-2.2 0h4.4',
  check: 'M-1.9 .1l1.3 1.3 2.5-2.7',
  cross: 'M-1.5 -1.5l3 3M1.5 -1.5l-3 3',
  arrow: 'M-2.1 0h4M.3 -1.8l1.8 1.8-1.8 1.8',
  down: 'M0 -2.1v4M-1.8 .3l1.8 1.8 1.8-1.8',
  refresh: 'M-2.2 .2A2.2 2.2 0 0 1 1.5 -1.6M2.2 -.2A2.2 2.2 0 0 1 -1.5 1.6',
  question: 'M-1.3 -1.1a1.35 1.35 0 1 1 1.9 1.2c-.45.25-.6.5-.6 1',
  info: 'M0 -.5v2.6',
  bang: 'M0 -2.2v2.4',
} as const
type Glyph = keyof typeof GLYPHS | 'bolt' | 'clock'

/** A round badge with a glyph, centre (cx, cy), radius r (3.8 at 16 px, 7.5 at 32 px), cut out of what is behind by a paper ring. */
export const badge = (cx: number, cy: number, r: number, glyph: Glyph, paint: Paint = 'g'): Shape[] => {
  const k = r / 3.8
  const g: Shape[] = []
  if (glyph === 'bolt') g.push(fill('M.7 -2.7L-1.7 .5h1.6l-.6 2.3 2.5-3.3H.2z', 'W'))
  else if (glyph === 'clock') g.push(line('M0 -2v2l1.4 1', 'W', 1.1, R))
  else g.push(line(GLYPHS[glyph], 'W', 1.3, R))
  if (glyph === 'refresh') g.push(fill('M2.8 -2.6l.1 2.4-2.3-.6zM-2.8 2.6l-.1-2.4 2.3.6z', 'W'))
  if (glyph === 'question' || glyph === 'bang') g.push(circle(0, 2, 0.7, 'W', 'none'))
  if (glyph === 'info') g.push(circle(0, -2, 0.75, 'W', 'none'))
  return [circle(cx, cy, r, paint, 'P', { strokeWidth: r > 5 ? 1.5 : 1 }), group({ transform: `translate(${cx} ${cy}) scale(${k})` }, ...g)]
}

/** Two round arrows chasing each other (refresh), centre (cx, cy), radius r. */
const cycle = (cx: number, cy: number, r: number, paint: Paint = 'g', w = 1.4): Shape[] => {
  const s = r * 0.78
  return [
    line(`M${cx - r} ${cy}a${r} ${r} 0 0 1 ${r * 1.7} ${-r * 0.5}`, paint, w),
    tip(cx + r * 0.95, cy - r * 0.15, 65, s, paint),
    line(`M${cx + r} ${cy}a${r} ${r} 0 0 1 ${-r * 1.7} ${r * 0.5}`, paint, w),
    tip(cx - r * 0.95, cy + r * 0.15, 245, s, paint),
  ]
}

/** A picture: frame, sky, sun and two green hills. */
const picture = (x: number, y: number, w: number, h: number): Shape[] => [
  rect(x, y, w, h, 'B'),
  circle(x + w * 0.72, y + h * 0.3, Math.max(1.2, h * 0.13), 'a', 'none'),
  path(`M${x} ${y + h}V${y + h * 0.72}l${w * 0.3} ${-h * 0.36}l${w * 0.3} ${h * 0.4}l${w * 0.15} ${-h * 0.14}l${w * 0.25} ${h * 0.22}V${y + h}z`, 'g', 'none'),
  rect(x, y, w, h, 'none'),
]

/** A chain link pair, on the diagonal from (x, y), size s (1 at 16 px, 2 at 32 px). */
const chain = (x: number, y: number, s = 1, paint: Paint = 'b'): Shape[] => [
  group({ transform: `translate(${x} ${y}) scale(${s}) rotate(-45)` },
    rect(-6.2, -1.9, 6.4, 3.8, 'none', 'L', { rx: 1.9, strokeWidth: 3 / s + 0.4 }),
    rect(-6.2, -1.9, 6.4, 3.8, 'none', paint, { rx: 1.9, strokeWidth: 1.6 }),
    rect(-0.2, -1.9, 6.4, 3.8, 'none', 'L', { rx: 1.9, strokeWidth: 3 / s + 0.4 }),
    rect(-0.2, -1.9, 6.4, 3.8, 'none', paint, { rx: 1.9, strokeWidth: 1.6 })),
]

/** A speech bubble (comments), x 1.5–14.5. */
const bubble16 = (x: number, y: number, w: number, h: number, paint: Paint = 'A'): Shape =>
  path(`M${x} ${y}h${w}v${h}h${-w + 5}l-3 2.5v-2.5h-2z`, paint, 'L', R)

/** A calendar: binder rings, coloured header band, day grid. */
const calendar = (x: number, y: number, w: number, h: number, head: Paint = 'r', big = false): Shape[] => {
  const hh = big ? 6 : 3
  const out: Shape[] = [
    rect(x, y, w, h, 'P', 'L', { rx: big ? 1.5 : 0.8 }),
    path(`M${x} ${y + hh}V${y + (big ? 1.5 : 0.8)}a${big ? 1.5 : 0.8} ${big ? 1.5 : 0.8} 0 0 1 ${big ? 1.5 : 0.8} ${-(big ? 1.5 : 0.8)}h${w - (big ? 3 : 1.6)}a${big ? 1.5 : 0.8} ${big ? 1.5 : 0.8} 0 0 1 ${big ? 1.5 : 0.8} ${big ? 1.5 : 0.8}V${y + hh}z`, head, 'L', R),
  ]
  const cols = big ? 4 : 3
  const rows = big ? 3 : 2
  const cw = (w - (big ? 6 : 3)) / cols
  const rh = (h - hh - (big ? 5 : 3)) / rows
  for (let i = 0; i < cols; i++) for (let j = 0; j < rows; j++) {
    out.push(rect(x + (big ? 3 : 1.5) + i * cw + (big ? 0.5 : 0.25), y + hh + (big ? 2.5 : 1.5) + j * rh + (big ? 0.5 : 0.25), cw - (big ? 1.5 : 1), rh - (big ? 1.5 : 1), 'S', 'none'))
  }
  out.push(line(`M${x + w * 0.3} ${y - (big ? 1.5 : 1)}v${big ? 3.5 : 2}M${x + w * 0.7} ${y - (big ? 1.5 : 1)}v${big ? 3.5 : 2}`, 'L', big ? 1.6 : 1.1))
  return out
}

/** A form control panel: a ticked checkbox, a chosen radio and a slider. */
const controls = (big: boolean): Shape[] => big
  ? [
    rect(2.5, 4.5, 27, 23, 'P', 'L', { rx: 2 }),
    rect(6.5, 8.5, 6, 6, 'g', 'L', { rx: 1 }), line('M7.8 11.6l1.5 1.5 2.7-3', 'W', 1.6, R), line('M15.5 11.5h10', 'S', 2),
    circle(9.5, 21, 3, 'P'), circle(9.5, 21, 1.6, 'b', 'none'), line('M15.5 21h10', 'S', 2),
  ]
  : [
    rect(1.5, 2.5, 13, 11, 'P', 'L', { rx: 1 }),
    rect(3.5, 4.5, 3, 3, 'g', 'L', { rx: 0.5 }), line('M4.1 6l.7.7 1.2-1.4', 'W', 0.9, R), line('M8.5 6h4', 'S', 1.2),
    circle(5, 10.5, 1.6, 'P'), circle(5, 10.5, 0.7, 'b', 'none'), line('M8.5 10.5h4', 'S', 1.2),
  ]

// ------------------------------------------------------------------ Insert

const INSERT: Record<string, IconArt> = {
  /** PivotTable: a table whose row and column headers are tinted, a blue turn arrow at the corner. */
  'sheet-data-pivot-icon': {
    s: [
      ...table(1.5, 1.5, 13, 13, 3, 3, { col: 'G' }),
      rect(6, 6, 9, 9, 'P', 'none'),
      line('M7.5 14V11a3 3 0 0 1 3-3h1.5', 'b', 1.4),
      tip(14.5, 8, 0, 2.6),
      tip(7.5, 15.2, 90, 2.6),
    ],
    l: [
      ...table(2.5, 3.5, 27, 25, 4, 4, { col: 'G' }),
      rect(13, 14, 17, 15, 'P', 'none'),
      line('M15.5 28V22a5.5 5.5 0 0 1 5.5-5.5h4.5', 'b', 2.4),
      tip(30, 16.5, 0, 4.4),
      tip(15.5, 30, 90, 4.4),
    ],
  },
  /** Fields, Items & Sets: a table with one column highlighted and an fx badge. */
  'sheet-data-calc-field-icon': {
    s: [
      ...table(1.5, 1.5, 12, 12, 3, 4),
      rect(5.5, 4.5, 4, 8.5, 'A', 'none'),
      line('M5.5 4.5v9M9.5 4.5v9', 'a'),
      circle(12, 12, 3.8, 'b', 'P'),
      line('M12.6 9.9h-.3a.8.8 0 0 0-.8.8v3.6M10.6 11.6h2', 'W', 1),
    ],
    l: [
      ...table(2.5, 3.5, 24, 23, 3, 4),
      rect(10.5, 9.5, 8, 16.5, 'A', 'none'),
      line('M10.5 9.5v17M18.5 9.5v17', 'a'),
      circle(23.5, 23.5, 7, 'b', 'P', { strokeWidth: 1.5 }),
      line('M24.8 19.3h-.8a1.6 1.6 0 0 0-1.6 1.6v7M20.4 22.5h3.6', 'W', 1.8),
      line('M25.3 23l2.2 3M27.5 23l-2.2 3', 'W', 1.4),
    ],
  },
  /** Refresh (a pivot): a pivot table and green round arrows. */
  'sheet-data-pivot-refresh-icon': {
    s: [...table(1.5, 1.5, 10, 9, 2, 3, { col: 'G' }), ...badge(11.5, 11.5, 3.8, 'refresh', 'g')],
  },
  /** Auto Refresh: a pivot table and a clock badge. */
  'sheet-data-auto-refresh-icon': {
    s: [...table(1.5, 1.5, 10, 9, 2, 3, { col: 'G' }), ...badge(11.5, 11.5, 3.8, 'clock', 'b')],
  },
  /** Shapes: an amber square, a blue circle and a green triangle. */
  'objects-shapes-icon': {
    s: [rect(1.5, 1.5, 7, 7, 'a', 'L', { rx: 0.5 }), circle(10.5, 5.5, 4, 'b'), path('M5.5 8.5l4.5 6.5H1z', 'g', 'L', R)],
    l: [
      rect(2.5, 3.5, 14, 14, 'a', 'L', { rx: 1 }),
      rect(4.5, 5.5, 5, 2, 'A', 'none', { rx: 0.5 }),
      circle(21, 11.5, 8, 'b', 'L'),
      line('M16.5 7.5a6 6 0 0 1 4-2.5', 'B', 1.6),
      path('M11.5 15.5l9 14h-18z', 'g', 'L', R),
      path('M11.5 19.5l2 3h-4z', 'G', 'none'),
    ],
  },
  /** Text Box: a frame with corner handles and an A with text. */
  'objects-textbox-icon': {
    s: [
      rect(2.5, 2.5, 11, 11, 'P', 'L'),
      fill('M4.2 11.2l2.3-6.4h1.3l2.3 6.4H8.9l-.5-1.4H5.9l-.5 1.4zM6.25 8.7h1.8l-.9-2.6z', 'b'),
      line('M10.5 10.5h1.5', 'S', 1.2),
      ...[[2.5, 2.5], [13.5, 2.5], [2.5, 13.5], [13.5, 13.5]].map(([x, y]) => rect(x - 1.5, y - 1.5, 3, 3, 'b', 'P', { strokeWidth: 0.8 })),
    ],    l: [
      rect(4.5, 5.5, 23, 21, 'P', 'L'),
      group({ transform: 'translate(0 .5) scale(2)' }, fill('M4.2 11.2l2.3-6.4h1.3l2.3 6.4H8.9l-.5-1.4H5.9l-.5 1.4zM6.25 8.7h1.8l-.9-2.6z', 'b')),
      line('M23.5 11v11.5', 'S', 1.6),
      ...[[4.5, 5.5], [27.5, 5.5], [4.5, 26.5], [27.5, 26.5]].map(([x, y]) => rect(x - 2, y - 2, 4, 4, 'b', 'P', { strokeWidth: 1 })),
    ],
  },
  /** Linked Picture: a picture with a chain link badge. */
  'objects-picture-icon': {
    s: [...picture(0.5, 1.5, 12, 9), circle(11.5, 11.5, 4.3, 'P', 'none'), ...chain(11.5, 11.5, 0.62)],
  },
  /** Charts: a card with three bars (blue, green, amber) and a trend line. */
  'sheet-chart-icon': {
    s: [
      rect(1.5, 1.5, 13, 13, 'P', 'L', { rx: 1 }),
      rect(3.5, 8.5, 2.5, 4, 'b', 'L'),
      rect(7, 5.5, 2.5, 7, 'g', 'L'),
      rect(10.5, 7.5, 2.5, 5, 'a', 'L'),
      line('M3 12.5h10.5', 'S'),
      line('M3.5 6l3.5-2.5 3 1.5 3.5-2.5', 'r', 1.1, R),
    ],
    l: [
      rect(2.5, 3.5, 27, 25, 'P', 'L', { rx: 1.5 }),
      line('M6.5 8.5v16h20', 'S', 1.2),
      line('M6.5 12.5h20M6.5 16.5h20M6.5 20.5h20', 'S', 1, { strokeDasharray: '1 1.5', strokeLinecap: 'butt' }),
      rect(9.5, 15.5, 4, 9, 'b', 'L'),
      rect(15.5, 10.5, 4, 14, 'g', 'L'),
      rect(21.5, 13.5, 4, 11, 'a', 'L'),
      line('M10.5 13l6-5.5 5 3 5.5-5', 'r', 1.6, R),
      circle(16.5, 7.5, 1.4, 'P', 'r'), circle(21.5, 10.5, 1.4, 'P', 'r'),
    ],
  },
  /** Sparklines: a row of cells, one with a small green line in it. */
  'sheet-sparkline-icon': {
    s: [
      rect(0.5, 4.5, 15, 7, 'P'),
      line('M5.5 4.5v7', 'S'),
      line('M2 8h2', 'S', 1.2),
      line('M7 10l2-3.5 1.6 2 1.6-3.5 1.8 2.5', 'g', 1.2, R),
      circle(14, 7.5, 0.9, 'r', 'none'),
    ],
    l: [
      rect(1.5, 7.5, 29, 17, 'P'),
      rect(2, 8, 28, 4, 'G', 'none'),
      line('M1.5 12.5h29', 'g'),
      line('M10.5 7.5v17', 'S'),
      line('M4 16.5h4M4 20.5h3', 'S', 1.6),
      line('M13 21.5l3-5 2.5 2.5 3-6 3 4 3-3', 'g', 1.8, R),
      circle(13, 21.5, 1.3, 'r', 'none'),
      circle(21.5, 13, 1.3, 'b', 'none'),
      circle(28.5, 14.5, 1.3, 'g', 'none'),
    ],
  },
  /** Slicer: a panel with a title bar and three buttons, two chosen. */
  'dashboard-slicer-icon': {
    s: [
      rect(2.5, 0.5, 11, 15, 'P', 'L', { rx: 1 }),
      rect(3, 1, 10, 3, 'b', 'none'),
      line('M2.5 4.5h11'),
      rect(4.5, 6.5, 7, 2, 'B', 'b'),
      rect(4.5, 9.5, 7, 2, 'B', 'b'),
      rect(4.5, 12.5, 7, 1.5, 'P', 'S'),
    ],
    l: [
      rect(5.5, 2.5, 21, 27, 'P', 'L', { rx: 1.5 }),
      path('M5.5 9.5V4a1.5 1.5 0 0 1 1.5-1.5h18a1.5 1.5 0 0 1 1.5 1.5v5.5z', 'b', 'L'),
      line('M8.5 6h8', 'W', 1.6),
      funnel16('W').map(([t, a]) => [t, { ...a, transform: 'translate(19.5 2.8) scale(.38)', stroke: 'none' }] as Shape)[0],
      rect(8.5, 12.5, 15, 4, 'B', 'b', { rx: 1 }),
      rect(8.5, 18.5, 15, 4, 'B', 'b', { rx: 1 }),
      rect(8.5, 24.5, 15, 3, 'P', 'S', { rx: 1 }),
      line('M11 14.5h7M11 20.5h5', 'b', 1.2),
    ],
  },
  /** Timeline: a panel with a month track and a chosen span. */
  'dashboard-timeline-icon': {
    s: [
      rect(0.5, 3.5, 15, 9, 'P', 'L', { rx: 1 }),
      line('M2.5 6h4', 'S', 1.2),
      line('M2.5 9.5v1M5 9.5v1M7.5 9.5v1M10 9.5v1M12.5 9.5v1', 'S'),
      rect(4.5, 8, 6, 3, 'b', 'L'),
    ],
    l: [
      rect(1.5, 6.5, 29, 19, 'P', 'L', { rx: 1.5 }),
      line('M4.5 10.5h9', 'b', 1.6),
      line('M23 10.5h4', 'S', 1.6),
      line('M4.5 14.5h23', 'S'),
      line('M6.5 17v4M11 17v4M15.5 17v4M20 17v4M24.5 17v4', 'S'),
      rect(9.5, 16.5, 12, 5, 'b', 'L'),
      rect(8, 15.5, 3, 7, 'P', 'L', { rx: 1 }),
      rect(20, 15.5, 3, 7, 'P', 'L', { rx: 1 }),
    ],
  },
  /** Pictures: a picture with a green plus badge. */
  AddImageIcon: {
    s: [...picture(0.5, 1.5, 12, 10), ...badge(11.5, 11.5, 3.8, 'plus', 'g')],
    l: [...picture(1.5, 3.5, 25, 20), rect(1.5, 3.5, 25, 20, 'none', 'L', { rx: 1 }), ...badge(24, 24, 7, 'plus', 'g')],
  },
  /** Link: two blue chain links over a page. */
  LinkIcon: {
    s: [...chain(8, 8, 1)],
    l: [...page(4.5, 2.5, 17, 22, 5), line('M8 10.5h7M8 14.5h10M8 18.5h5', 'S', 1.4), ...chain(20, 21, 1.55)],
  },
  /** New Comment: an amber speech bubble with a plus badge. */
  InsertCommentDoubleIcon: {
    s: [bubble16(1.5, 1.5, 12, 9), line('M4 4.5h7M4 7h4', 'a', 1.1), ...badge(11.5, 11.5, 3.8, 'plus', 'g')],
  },
  /** Comments: two speech bubbles. */
  CommentIcon: {
    s: [
      path('M5.5 5.5h9v7h-1.5v2l-2.5-2H5.5z', 'P', 'L', R),
      bubble16(1.5, 1.5, 9, 6.5),
      line('M3.5 4h5M3.5 6h3', 'a', 1),
      line('M8 9.5h4', 'S', 1),
    ],
  },
  /** Controls: a panel with a checkbox, a radio and lines. */
  'objects-controls-icon': { s: controls(false), l: controls(true) },
  /** Checkbox: a ticked green box. */
  CheckboxIcon: { s: [rect(2.5, 2.5, 11, 11, 'g', 'L', { rx: 1.5 }), line('M5 8.2l2 2 4-4.4', 'W', 1.6, R)] },
  /** Dropdown: a cell with its arrow button and the open list, one item chosen. */
  DropdownListIcon: {
    s: [
      rect(0.5, 1.5, 15, 4, 'P'),
      rect(11.5, 1.5, 4, 4, 'S'),
      path('M12.4 3l1.1 1.3 1.1-1.3z', 'L', 'none'),
      rect(0.5, 5.5, 11, 9, 'P'),
      rect(1, 8, 10, 3, 'B', 'none'),
      line('M2.5 7h5M2.5 12.5h4', 'S', 1), line('M2.5 9.5h6', 'b', 1),
    ],
  },
  /** Date: a calendar with a red header. */
  DatePickerIcon: { s: [...calendar(1.5, 2.5, 13, 12, 'r'), rect(10, 10.5, 2.5, 2.2, 'b', 'none')] },
  /** Data Bar: cells holding bars of different lengths. */
  DataBarIcon: {
    s: [
      rect(1.5, 1.5, 13, 13, 'P'),
      line('M1.5 5.5h13M1.5 10h13', 'S'),
      rect(2.5, 2.5, 10, 2, 'g', 'none'),
      rect(2.5, 6.8, 6, 2.2, 'g', 'none'),
      rect(2.5, 11.3, 3.5, 2.2, 'g', 'none'),
      rect(1.5, 1.5, 13, 13, 'none'),
    ],
    l: [
      rect(3.5, 3.5, 25, 25, 'P'),
      line('M3.5 11.5h25M3.5 20.5h25', 'S'),
      rect(5, 5.5, 20, 4.5, 'G', 'g'),
      rect(5, 5.5, 13, 4.5, 'g', 'none'),
      rect(5, 14, 13, 4.5, 'G', 'g'),
      rect(5, 14, 8, 4.5, 'g', 'none'),
      rect(5, 22.5, 7, 4.5, 'G', 'g'),
      rect(5, 22.5, 4, 4.5, 'g', 'none'),
      rect(3.5, 3.5, 25, 25, 'none'),
    ],
  },
  /** Icon Set: a green up arrow, an amber level arrow and a red down arrow beside cells. */
  RatingIcon: {
    s: [
      circle(3.5, 3, 2.2, 'g'), line('M3.5 4.2V1.9M2.5 2.9l1-1 1 1', 'W', 0.9, R),
      circle(3.5, 8, 2.2, 'a'), line('M2.3 8h2.3M3.6 7l1 1-1 1', 'W', 0.9, R),
      circle(3.5, 13, 2.2, 'r'), line('M3.5 11.8v2.3M2.5 13.1l1 1 1-1', 'W', 0.9, R),
      line('M7.5 3h7M7.5 8h5M7.5 13h6', 'S', 1.6),
    ],
  },
}


// ------------------------------------------------------------------ Page Layout

/** A portrait page, 16 px (x 3.5–12.5) and 32 px (x 6.5–25.5). */
const page16 = (): Shape[] => page(3.5, 1.5, 9, 13, 3)
const page32 = (): Shape[] => page(6.5, 2.5, 19, 27, 6)
/** Text lines on a page. */
const lines = (x: number, ys: number[], w: number, paint: Paint = 'S', width = 1): Shape => line(ys.map((y, i) => `M${x} ${y}h${i === ys.length - 1 ? Math.round(w * 0.6) : w}`).join(''), paint, width)
/** A double-headed blue arrow from (x1, y1) to (x2, y2). */
const span = (x1: number, y1: number, x2: number, y2: number, s = 2.2, w = 1.1): Shape[] => {
  const a = (Math.atan2(y2 - y1, x2 - x1) * 180) / Math.PI
  const k = s * 0.8 / Math.hypot(x2 - x1, y2 - y1)
  return [line(`M${x1 + (x2 - x1) * k} ${y1 + (y2 - y1) * k}L${x2 - (x2 - x1) * k} ${y2 - (y2 - y1) * k}`, 'b', w), tip(x2, y2, a, s), tip(x1, y1, a + 180, s)]
}
/** A printer, 16 px. */
const printer16 = (): Shape[] => [
  rect(4.5, 1.5, 7, 4.5, 'P'),
  rect(1.5, 5.5, 13, 6, 'S', 'L', { rx: 1 }),
  circle(12, 7.5, 0.8, 'g', 'none'),
  rect(4.5, 9.5, 7, 5, 'P'),
  line('M6 11.5h4M6 13h2.5', 'S'),
]

const PAGE_LAYOUT: Record<string, IconArt> = {
  /** Themes: a card with "Aa" and three colour swatches. */
  'wb-themes-icon': {
    s: [
      rect(1.5, 1.5, 13, 13, 'P', 'L', { rx: 1 }),
      fill('M3 8.5l2-5.5h1.2l2 5.5H7.1l-.45-1.3H4.55l-.45 1.3zM4.9 6.2h1.4L5.6 4.2z', 'r'),
      fill('M11.4 4.6c1 0 1.6.5 1.6 1.5v2.4h-1v-.4c-.25.3-.6.5-1.1.5-.75 0-1.3-.45-1.3-1.1 0-.7.55-1.1 1.6-1.1h.8c0-.5-.3-.8-.8-.8-.35 0-.7.1-1 .35l-.4-.75c.45-.3 1-.45 1.6-.45zm.6 2.3h-.65c-.5 0-.7.15-.7.4s.2.45.55.45c.4 0 .7-.2.8-.5z', 'b'),
      rect(3.5, 10.5, 3, 2.5, 'g', 'L'), rect(6.5, 10.5, 3, 2.5, 'a', 'L'), rect(9.5, 10.5, 3, 2.5, 'b', 'L'),
    ],
    l: [
      rect(2.5, 3.5, 27, 25, 'P', 'L', { rx: 1.5 }),
      fill('M5 17.5l4.4-11.5h2.4l4.4 11.5h-2.3l-1-2.8H8.3l-1 2.8zM9 12.8h3l-1.5-4.4z', 'r'),
      fill('M22.8 8.8c2.2 0 3.4 1.1 3.4 3.2v5.5h-2.1v-1c-.55.75-1.4 1.2-2.5 1.2-1.6 0-2.7-.95-2.7-2.3 0-1.5 1.2-2.3 3.4-2.3h1.8c0-1-.6-1.6-1.6-1.6-.75 0-1.4.25-2 .7l-.8-1.5c.9-.6 2-.9 3.1-.9zm.9 4.9h-1.4c-1 0-1.45.3-1.45.85s.45.95 1.2.95c.8 0 1.4-.4 1.65-1z', 'b'),
      rect(5.5, 21.5, 7, 4, 'g', 'L', { rx: 0.5 }), rect(12.5, 21.5, 7, 4, 'a', 'L', { rx: 0.5 }), rect(19.5, 21.5, 7, 4, 'b', 'L', { rx: 0.5 }),
    ],
  },
  /** Margins: a page with dashed blue margin guides around its text. */
  'print-margins-icon': {
    s: [...page16(), line('M5.5 3v10M10.5 4.5v8.5M4 4.5h7M4 12.5h8', 'b', 0.8, { strokeDasharray: '1 1', ...BUTT }), lines(6.5, [6.5, 8.5, 10.5], 3)],
    l: [
      ...page32(),
      line('M10.5 3v26M21.5 9v20M7 7.5h13M7 25.5h18', 'b', 1, { strokeDasharray: '2 1.5', ...BUTT }),
      lines(12.5, [11.5, 14.5, 17.5, 20.5], 8, 'S', 1.6),
    ],
  },
  /** Orientation: a portrait page behind a landscape one, a blue turn arrow. */
  'print-orientation-icon': {
    s: [rect(1.5, 1.5, 7, 10, 'S'), rect(4.5, 7.5, 10, 7, 'P'), lines(6.5, [10, 12], 6), line('M10.5 1.5a3.5 3.5 0 0 1 3.5 3.5', 'b', 1.2), tip(14, 6.5, 90, 2)],
    l: [
      ...page(2.5, 2.5, 14, 20, 4, 'S'),
      rect(8.5, 14.5, 21, 14, 'P', 'L', { rx: 0.5 }),
      lines(11.5, [19.5, 22.5, 25.5], 15, 'S', 1.4),
      line('M20.5 3.5a7 7 0 0 1 7 6.5', 'b', 2),
      tip(27.5, 12.5, 90, 3.6),
    ],
  },
  /** Size: a small page in front of a large one, a blue measuring arrow. */
  'print-size-icon': {
    s: [rect(4.5, 0.5, 10, 12, 'S'), ...page(1.5, 4.5, 7, 9, 2.5), ...span(1.5, 15, 8.5, 15, 1.6, 0.9)],
    l: [
      ...page(10.5, 1.5, 19, 24, 5, 'S'),
      ...page(3.5, 9.5, 13, 17, 4),
      lines(6, [16.5, 19.5, 22.5], 7, 'S', 1.2),
      ...span(3.5, 29.5, 16.5, 29.5, 2.8, 1.4),
    ],
  },
  /** Print Area: a sheet with a blue dashed area marked on it. */
  'print-area-icon': {
    s: [...sheet16(1.5, 1.5, 13, 13), rect(3.5, 5.5, 8, 6, 'B', 'b', { strokeDasharray: '1.5 1', ...BUTT })],
    l: [
      ...sheet32(2.5, 2.5, 27, 27),
      rect(9.5, 10.5, 15, 13, 'B', 'b', { strokeWidth: 1.5, strokeDasharray: '3 2', ...BUTT }),
      ...[[9.5, 10.5], [24.5, 10.5], [9.5, 23.5], [24.5, 23.5]].map(([x, y]) => rect(x - 1.5, y - 1.5, 3, 3, 'b', 'P', { strokeWidth: 0.8 })),
    ],
  },
  /** Breaks: two pages, one above the other, cut by a dashed blue break line. */
  'print-breaks-icon': {
    s: [path('M3.5 1.5h9v5h-9z', 'P', 'L'), path('M3.5 14.5h9v-5h-9z', 'P', 'L'), lines(5, [3.5, 5], 5), lines(5, [11.5, 13], 5), line('M1 8h14', 'b', 1.2, { strokeDasharray: '2 1.2', ...BUTT })],
    l: [
      path('M6.5 2.5h19v10h-19z', 'P'), path('M6.5 29.5h19v-10h-19z', 'P'),
      lines(9.5, [5.5, 8.5], 12, 'S', 1.4), lines(9.5, [23.5, 26.5], 12, 'S', 1.4),
      line('M1.5 16h29', 'b', 2, { strokeDasharray: '3.5 2', ...BUTT }),
      tip(4.5, 16, 0, 3.4), tip(27.5, 16, 180, 3.4),
    ],
  },
  /** Print Titles: two pages each topped by the same green title row. */
  'print-titles-icon': {
    s: [
      rect(1.5, 1.5, 8, 10, 'P'), rect(2, 2, 7, 2.5, 'G', 'none'), line('M1.5 4.5h8', 'g'),
      rect(6.5, 4.5, 8, 10, 'P'), rect(7, 5, 7, 2.5, 'G', 'none'), line('M6.5 7.5h8', 'g'), lines(8, [9.5, 11.5], 5),
    ],
    l: [
      rect(2.5, 2.5, 17, 21, 'P'), rect(3, 3, 16, 5, 'G', 'none'), line('M2.5 8.5h17', 'g'), line('M5 5.5h8', 'g', 1.4),
      rect(12.5, 8.5, 17, 21, 'P'), rect(13, 9, 16, 5, 'G', 'none'), line('M12.5 14.5h17', 'g'), line('M15 11.5h8', 'g', 1.4),
      lines(15, [18.5, 21.5, 24.5], 11, 'S', 1.4),
    ],
  },
  /** Page Setup: a page with a gear. */
  'print-setup-icon': {
    s: [...page(1.5, 1.5, 9, 12, 3), lines(3.5, [6.5, 8.5], 4), group({ transform: 'translate(7.5 7.5) scale(.5)' }, ...gear16('S').map(([t, a]) => [t, { ...a, strokeWidth: 1.3 }] as Shape))],
  },
  /** Scale: a page with a diagonal blue double arrow. */
  'print-scale-icon': {
    s: [rect(1.5, 1.5, 13, 13, 'P'), rect(1.5, 8.5, 6, 6, 'B'), ...span(4.5, 11.5, 12.5, 3.5, 2.2, 1.1)],
    l: [
      rect(2.5, 2.5, 27, 27, 'P', 'L', { rx: 0.5 }),
      rect(2.5, 16.5, 13, 13, 'B', 'L'),
      line('M2.5 9.5h4M9.5 2.5v4', 'S'),
      ...span(8, 24, 25.5, 6.5, 4, 2),
    ],
  },
  /** Width: a page with a horizontal blue double arrow. */
  'print-width-icon': { s: [rect(2.5, 1.5, 11, 13, 'P'), lines(4.5, [4, 11.5, 13], 7), ...span(3.5, 7.5, 12.5, 7.5, 2.2, 1.1)] },
  /** Height: a page with a vertical blue double arrow. */
  'print-height-icon': { s: [rect(2.5, 1.5, 11, 13, 'P'), lines(4.5, [5, 7, 9, 11], 3.5), ...span(11, 2.5, 11, 13.5, 2.2, 1.1)] },
  /** Gridlines: a grid of cells with a green check. */
  'print-grid-icon': {
    s: [rect(1.5, 1.5, 11, 11, 'P'), line('M5.5 1.5v11M9 1.5v11M1.5 5.5h11M1.5 9h11', 'S'), rect(1.5, 1.5, 11, 11, 'none'), ...badge(11.5, 11.5, 3.8, 'check', 'g')],
    l: [
      rect(2.5, 2.5, 23, 23, 'P'),
      line('M8.5 2.5v23M14.5 2.5v23M20.5 2.5v23M2.5 8.5h23M2.5 14.5h23M2.5 20.5h23', 'S', 1.2),
      rect(2.5, 2.5, 23, 23, 'none'),
      ...badge(24, 24, 7, 'check', 'g'),
    ],
  },
  /** Headings: a sheet with lettered column and numbered row headings. */
  'print-headings-icon': {
    s: [
      rect(1.5, 1.5, 13, 13, 'P'),
      rect(2, 2, 12, 3, 'G', 'none'), rect(2, 5, 3, 9, 'G', 'none'),
      line('M1.5 5.5h13M5.5 1.5v13', 'g'),
      line('M10 5.5v9M5.5 10h9', 'S'),
      line('M7 3.5h2M11 3.5h2M3.5 7v2M3.5 11v2', 'g', 1),
      rect(1.5, 1.5, 13, 13, 'none'),
    ],
  },
  /** Page Break Preview: a sheet split into two pages by blue borders, one dashed. */
  'print-breakview-icon': {
    s: [...sheet16(1.5, 1.5, 13, 13), rect(1.5, 1.5, 13, 13, 'none', 'b', { strokeWidth: 1.4 }), line('M8 1.5v13', 'b', 1.2, { strokeDasharray: '1.5 1', ...BUTT })],
    l: [
      ...sheet32(2.5, 3.5, 27, 25),
      rect(2.5, 3.5, 27, 25, 'none', 'b', { strokeWidth: 2.2 }),
      line('M16 3.5v25', 'b', 2, { strokeDasharray: '3 2', ...BUTT }),
      fill('M8.6 15.5h1.9v7.5H9v-5.6l-1.2.6-.5-1.2zM20.4 17c0-1 .9-1.6 2-1.6 1.2 0 2 .7 2 1.8 0 .9-.5 1.5-1.4 2.3l-1 .9h2.5V23h-4.3v-1.1l2-1.9c.6-.6.8-.9.8-1.3s-.3-.7-.7-.7c-.45 0-.75.3-.8.8z', 'b', { opacity: 0.5 }),
    ],
  },
  /** Print: a printer. */
  'print-icon': {
    s: printer16(),
    l: [
      rect(8.5, 2.5, 15, 9, 'P'),
      line('M11 5.5h8M11 8h6', 'S', 1.2),
      path('M3.5 13a2.5 2.5 0 0 1 2.5-2.5h20a2.5 2.5 0 0 1 2.5 2.5v10.5h-25z', 'S', 'L', R),
      rect(4, 11, 24, 3, 'P', 'none', { opacity: 0.35 }),
      circle(24.5, 15, 1.3, 'g', 'none'),
      rect(8.5, 18.5, 15, 11, 'P'),
      line('M8.5 20.5h15', 'S'),
      line('M11 23.5h10M11 26.5h6', 'B', 1.4),
    ],
  },
  /** Export PDF: a page with a red label and an arrow out. */
  'print-pdf-icon': {
    s: [...page16(), lines(5.5, [4.5, 6.5], 4), rect(1.5, 8.5, 9, 5, 'r', 'L', { rx: 0.5 }), line('M3 12.5v-2.6h1a.7.7 0 0 1 0 1.4h-1M5.6 12.5V9.9h.6a1.3 1.3 0 0 1 0 2.6zM8.4 12.5V9.9h1.3M8.4 11.2h1', 'W', 0.7)],
    l: [
      ...page32(),
      lines(10, [8.5, 11.5], 10, 'S', 1.4),
      rect(2.5, 15.5, 20, 10, 'r', 'L', { rx: 1 }),
      line('M5.5 23v-5.5h2a1.5 1.5 0 0 1 0 3h-2M11 23v-5.5h1.3a2.75 2.75 0 0 1 0 5.5zM17 23v-5.5h3M17 20.2h2.4', 'W', 1.4, R),
    ],
  },
}

// ------------------------------------------------------------------ Formulas

/** The "fx" mark, top-left at (x, y), k = 1 for about 6.5 × 7 px. */
export const fx = (x: number, y: number, k = 1, paint: Paint = 'b', w = 1.3): Shape =>
  group({ transform: `translate(${x} ${y}) scale(${k})` },
    line('M3 0h-.8A1.4 1.4 0 0 0 .8 1.4V7M0 2.7h2.7', paint, w / k),
    line('M3.7 3l2.7 4M6.4 3l-2.7 4', paint, w / k))
/** A name tag (amber label with a hole), pointing right, left edge x, centre y, length w, height h. */
const tag = (x: number, y: number, w: number, h: number, big = false): Shape[] => [
  path(`M${x} ${y - h / 2}h${w}l${h / 2} ${h / 2}-${h / 2} ${h / 2}h${-w}z`, 'a', 'L', R),
  circle(x + w + h / 2 - (big ? 3.5 : 2.2), y, big ? 1.4 : 0.8, 'P'),
  line(`M${x + (big ? 3 : 1.8)} ${y}h${w * 0.55}`, 'o', big ? 1.6 : 1),
]
/** A calculator, x..x+w, y..y+h: grey body, green display, keys, an amber equals key. */
const calculator = (x: number, y: number, w: number, h: number, big = false): Shape[] => {
  const out: Shape[] = [rect(x, y, w, h, 'S', 'L', { rx: big ? 2 : 1 }), rect(x + (big ? 2 : 1.5), y + (big ? 2 : 1.5), w - (big ? 4 : 3), big ? 5 : 2.5, 'G', 'L', { rx: 0.5 })]
  const top = y + (big ? 9 : 5)
  const cols = 3
  const rows = big ? 3 : 2
  const kw = (w - (big ? 4 : 3) - (cols - 1) * (big ? 1.5 : 1)) / cols
  const kh = (y + h - (big ? 2 : 1.5) - top - (rows - 1) * (big ? 1.5 : 1)) / rows
  for (let i = 0; i < cols; i++) for (let j = 0; j < rows; j++) {
    const last = i === cols - 1 && j === rows - 1
    out.push(rect(x + (big ? 2 : 1.5) + i * (kw + (big ? 1.5 : 1)), top + j * (kh + (big ? 1.5 : 1)), kw, kh, last ? 'a' : 'P', 'none', { rx: 0.4 }))
  }
  if (big) out.push(line(`M${x + 4.5} ${y + 4.5}h${w - 9}`, 'g', 1.4))
  return out
}
/** Cells for tracing: a small cell at (x, y) with a blue dot. */
const traceCell = (x: number, y: number, paint: Paint = 'P'): Shape[] => [rect(x, y, 4, 4, paint), circle(x + 2, y + 2, 0.9, 'b', 'none')]
/** A window with a blue title bar. */
const window16 = (x: number, y: number, w: number, h: number, big = false): Shape[] => [
  rect(x, y, w, h, 'P', 'L', { rx: big ? 1.5 : 1 }),
  path(`M${x} ${y + (big ? 5 : 3)}V${y + (big ? 1.5 : 1)}a${big ? 1.5 : 1} ${big ? 1.5 : 1} 0 0 1 ${big ? 1.5 : 1} ${-(big ? 1.5 : 1)}h${w - (big ? 3 : 2)}a${big ? 1.5 : 1} ${big ? 1.5 : 1} 0 0 1 ${big ? 1.5 : 1} ${big ? 1.5 : 1}V${y + (big ? 5 : 3)}z`, 'b', 'L'),
]
/** An eye, centre (cx, cy), half-width r. */
const eye = (cx: number, cy: number, r: number, iris: Paint = 'b'): Shape[] => [
  path(`M${cx - r} ${cy}c${r * 0.5} ${-r * 0.75} ${r * 1.5} ${-r * 0.75} ${2 * r} 0c${-r * 0.5} ${r * 0.75} ${-r * 1.5} ${r * 0.75} ${-2 * r} 0z`, 'P', 'L', R),
  circle(cx, cy, r * 0.42, iris, 'L'),
  circle(cx, cy, r * 0.16, 'L', 'none'),
]
/** Coins: an amber stack of n coins, centre x, bottom y, half-width r. */
const coins = (cx: number, y: number, r: number, n: number, big = false): Shape[] => {
  const t = big ? 3 : 1.8
  const ry = big ? 2 : 1.1
  const out: Shape[] = []
  for (let i = 0; i < n; i++) {
    const cy = y - ry - i * t
    out.push(path(`M${cx - r} ${cy - t}v${t}a${r} ${ry} 0 0 0 ${2 * r} 0v${-t}`, 'a', 'L'))
    out.push(['ellipse', { cx, cy: cy - t, rx: r, ry, fill: 'A', stroke: 'L' }])
  }
  return out
}

const FORMULAS: Record<string, IconArt> = {
  /** Common Functions (Insert Function): a blue fx on a paper card with a green formula line. */
  FunctionIcon: {
    s: [rect(1.5, 1.5, 13, 13, 'P', 'L', { rx: 1 }), fx(4, 3.5, 1.05, 'b', 1.5), line('M3.5 12.5h9', 'g', 1.2)],
    l: [
      rect(2.5, 3.5, 27, 25, 'P', 'L', { rx: 1.5 }),
      rect(3, 4, 26, 4, 'B', 'none'), line('M2.5 8.5h27'),
      circle(6, 6, 0.9, 'r', 'none'), circle(9, 6, 0.9, 'a', 'none'), circle(12, 6, 0.9, 'g', 'none'),
      fx(8, 11.5, 2, 'b', 2.6),
      line('M6.5 25h19', 'g', 1.8),
    ],
  },
  /** Financial: an amber coin stack in front of a green banknote. */
  FinancialFunctionIcon: {
    s: [rect(0.5, 2.5, 12, 7, 'g', 'L', { rx: 1 }), ['ellipse', { cx: 6.5, cy: 6, rx: 2.4, ry: 2.2, fill: 'G', stroke: 'none' }], ...coins(11, 15, 3.5, 3)],
    l: [
      rect(1.5, 4.5, 23, 14, 'g', 'L', { rx: 1.5 }),
      rect(3.5, 6.5, 19, 10, 'none', 'G', { rx: 1 }),
      ['ellipse', { cx: 13, cy: 11.5, rx: 4, ry: 3.8, fill: 'G', stroke: 'none' }],
      line('M14.6 9.6c-.4-.5-1-.8-1.7-.8-.9 0-1.6.5-1.6 1.2s.7 1 1.6 1.2 1.6.5 1.6 1.2-.7 1.2-1.6 1.2c-.8 0-1.4-.4-1.8-.9M13 7.6v7.8', 'g', 1.2),
      ...coins(23, 30, 6.5, 3, true),
    ],
  },
  /** Logical: a fork from a blue node to a green tick and a red cross. */
  LogicalFunctionIcon: {
    s: [
      line('M4 8h2.5l3-4M6.5 8l3 4', 'L', 1.1, R),
      path('M4 8l-2.5-2.5L-1 8l2.5 2.5z', 'b', 'L', { ...R, transform: 'translate(2.5 0)' }),
      ...badge(12, 3.8, 3.2, 'check', 'g'),
      ...badge(12, 12.2, 3.2, 'cross', 'r'),
    ],
    l: [
      line('M8.5 16h5l6-8M13.5 16l6 8', 'L', 1.8, R),
      path('M2 16l5-5 5 5-5 5z', 'b', 'L', R),
      fill('M6.2 13.8h1.6v3.2H6.2zM6.2 17.6h1.6v1.4H6.2z', 'W'),
      ...badge(24, 8, 6.5, 'check', 'g'),
      ...badge(24, 24, 6.5, 'cross', 'r'),
    ],
  },
  /** Text: a big A beside text lines, a blue text cursor. */
  TextFunctionIcon: {
    s: [rect(1.5, 1.5, 13, 13, 'P', 'L', { rx: 1 }), fill('M3 11.5l2.6-7.5h1.5l2.6 7.5H8.2l-.55-1.7H5l-.55 1.7zM5.4 8.4h1.9l-.95-3z', 'b'), line('M11.5 4v8M10.5 4h2M10.5 12h2', 'a', 1.1)],
    l: [
      rect(2.5, 3.5, 27, 25, 'P', 'L', { rx: 1.5 }),
      fill('M5 22.5L10.4 8h3l5.4 14.5h-2.8l-1.3-3.7H9.2l-1.3 3.7zM10 16.4h4.4L12.2 10z', 'b'),
      line('M23.5 8v16M21 8h5M21 24h5', 'a', 1.8),
      line('M6 25.5h11', 'S', 1.4),
    ],
  },
  /** Date & Time: a calendar with a clock in front. */
  DateFunctionIcon: {
    s: [...calendar(0.5, 2.5, 11, 10, 'r'), circle(11.5, 11.5, 4, 'P'), line('M11.5 9.3v2.2l1.5 1', 'b', 1.1, R)],
    l: [
      ...calendar(1.5, 4.5, 22, 20, 'r', true),
      circle(23, 23, 7.5, 'P', 'L', { strokeWidth: 1.5 }),
      line('M23 17.5v1M28.5 23h-1M23 28.5v-1M17.5 23h1', 'S', 1.2),
      line('M23 19.5V23l2.5 2', 'b', 1.8, R),
    ],
  },
  /** Lookup & Reference: a table with a highlighted row under a magnifier. */
  LookupFunctionIcon: {
    s: [...table(0.5, 0.5, 12, 11, 3, 4), rect(1, 6, 11, 2.5, 'A', 'none'), line('M.5 6.2h12M.5 8.8h12', 'a'), ...magnifier16(10.5, 10.5, 2.8).map((sh, i) => (i === 0 ? line('M12.5 12.5l2.5 2.5', 'L', 2) : sh))],
    l: [
      ...table(1.5, 2.5, 24, 22, 3, 5),
      rect(2, 15.6, 23, 4.2, 'A', 'none'), line('M1.5 15.5h24M1.5 20h24', 'a'),
      line('M24 24l6 6', 'L', 4), line('M24 24l6 6', 'S', 1.8),
      circle(20, 20, 6, 'B', 'L', { strokeWidth: 1.5, fillOpacity: 0.85 }),
      line('M16.8 19a3.5 3.5 0 0 1 2.6-2.6', 'P', 1.4),
    ],
  },
  /** Math & Trig: four tiles with plus, minus, times and divide. */
  MathFunctionIcon: {
    s: [
      rect(1.5, 1.5, 6, 6, 'B', 'L', { rx: 1 }), rect(8.5, 1.5, 6, 6, 'G', 'L', { rx: 1 }),
      rect(1.5, 8.5, 6, 6, 'G', 'L', { rx: 1 }), rect(8.5, 8.5, 6, 6, 'A', 'L', { rx: 1 }),
      line('M4.5 3v3M3 4.5h3', 'b', 1.3), line('M10 4.5h3M3 11.5h3', 'g', 1.3), line('M10.4 9.9l2.2 2.2M12.6 9.9l-2.2 2.2', 'o', 1.3),
      circle(4.5, 9.9, 0.7, 'g', 'none'), circle(4.5, 13.1, 0.7, 'g', 'none'),
    ],
    l: [
      rect(2.5, 2.5, 13, 13, 'B', 'L', { rx: 2 }), rect(16.5, 2.5, 13, 13, 'G', 'L', { rx: 2 }),
      rect(2.5, 16.5, 13, 13, 'G', 'L', { rx: 2 }), rect(16.5, 16.5, 13, 13, 'A', 'L', { rx: 2 }),
      line('M9 5.5v7M5.5 9h7', 'b', 2.2), line('M19.5 9h7M5.5 23h7', 'g', 2.2), line('M20.5 20l5 5M25.5 20l-5 5', 'o', 2.2),
      circle(9, 19.6, 1.3, 'g', 'none'), circle(9, 26.4, 1.3, 'g', 'none'),
    ],
  },
  /** Statistical: bars under a bell curve. */
  StatisticalFunctionIcon: {
    s: [rect(2.5, 9.5, 2.5, 4, 'B'), rect(5.5, 5.5, 2.5, 8, 'b'), rect(8.5, 5.5, 2.5, 8, 'b'), rect(11.5, 9.5, 2.5, 4, 'B'), line('M1 13.5h14'), line('M1 12C4 12 4.5 3 8 3s4 9 7 9', 'r', 1.1)],
  },
  /** Engineering: a gear and an amber set square. */
  EngineeringFunctionIcon: {
    s: [group({ transform: 'translate(-1 -1) scale(.75)' }, ...gear16('S').map(([t, a]) => [t, { ...a, strokeWidth: 1.33 }] as Shape)), path('M6.5 14.5h8v-8z', 'a', 'L', R), path('M10 12.5h2.5V10z', 'P', 'L', R)],
  },
  /** Information: a blue i. */
  InformationFunctionIcon: { s: [...badge(8, 8, 6.5, 'info', 'b')].map((sh, i) => (i === 0 ? circle(8, 8, 6.5, 'b', 'L') : sh)) },
  /** Database: a database drum with an fx badge. */
  DatabaseFunctionIcon: {
    s: [...drum16('B'), circle(11.5, 11.5, 3.8, 'b', 'P'), line('M12.1 9.4h-.3a.8.8 0 0 0-.8.8v3.6M10.1 11.1h2', 'W', 1)],
  },
  /** Name Manager: an amber name tag over a table. */
  'sheet-audit-icon-names': {
    s: [...table(1.5, 1.5, 13, 9, 3, 3), ...tag(1.5, 11.5, 8, 5)],
    l: [...table(2.5, 2.5, 27, 18, 3, 3), ...tag(2.5, 23.5, 18, 10, true)],
  },
  /** Use in Formula: a name tag and a blue arrow into fx. */
  'sheet-audit-icon-use-name': { s: [...tag(0.5, 5, 7, 5), line('M7 11.5h3.5', 'b', 1.2), tip(12.5, 11.5, 0, 2.2), fx(9, 1, 0.75, 'b', 1.2)] },
  /** Create from Selection: a selected table and a name tag with a plus. */
  'sheet-audit-icon-create-names': { s: [...table(1.5, 1.5, 12, 8, 3, 3), rect(1.5, 1.5, 12, 8, 'none', 'b', { strokeWidth: 1.2 }), ...tag(0.5, 12.5, 6, 4), ...badge(11.5, 11.5, 3.8, 'plus', 'g')] },
  /** Apply Names: a name tag with a green tick. */
  'sheet-audit-icon-apply-names': { s: [...tag(0.5, 6, 9, 6), ...badge(11.5, 11.5, 3.8, 'check', 'g')] },
  /** Trace Precedents: blue arrows from two cells into a green one. */
  'sheet-audit-icon-precedents': {
    s: [...traceCell(0.5, 0.5), ...traceCell(0.5, 11.5), rect(10.5, 5.5, 5, 5, 'G', 'L'), line('M3 3l6 3.8M3 13l6-3.8', 'b', 1), tip(10.5, 7.2, 32, 2), tip(10.5, 8.8, -32, 2)],
  },
  /** Trace Dependents: blue arrows from a green cell out to two cells. */
  'sheet-audit-icon-dependents': {
    s: [rect(0.5, 5.5, 5, 5, 'G', 'L'), ...traceCell(11.5, 0.5), ...traceCell(11.5, 11.5), circle(3, 8, 0.9, 'b', 'none'), line('M3 8l7 -4.5M3 8l7 4.5', 'b', 1), tip(11.6, 2.6, -33, 2), tip(11.6, 13.4, 33, 2)],
  },
  /** Remove Arrows: a blue trace arrow struck out by a red cross. */
  'sheet-audit-icon-remove': { s: [...traceCell(0.5, 0.5), line('M3 3l6 6', 'b', 1), tip(10.5, 10.5, 45, 2.2), ...badge(11.5, 4.5, 3.6, 'cross', 'r')] },
  /** Show Formulas: a cell showing its formula, under an eye. */
  'sheet-audit-icon-show': { s: [rect(0.5, 6.5, 15, 8, 'P'), rect(1, 7, 4, 7, 'G', 'none'), line('M5.5 6.5v8', 'g'), fx(1.4, 8, 0.6, 'b', 1), line('M8 10.5h2M11.5 10.5h2.5', 'S', 1.1), ...eye(8, 3.2, 4.5)] },
  /** Error Checking: a sheet with an amber warning triangle. */
  'sheet-audit-icon-errors': { s: [...sheet16(0.5, 0.5, 11, 10), path('M11 7.5l4.5 7.5h-9z', 'a', 'L', R), line('M11 10v2', 'L', 1.2), circle(11, 13.5, 0.6, 'L', 'none')] },
  /** Evaluate Formula: fx under a magnifier. */
  'sheet-audit-icon-evaluate': { s: [rect(0.5, 1.5, 11, 9, 'P', 'L', { rx: 1 }), fx(2.5, 2.5, 0.95, 'b', 1.3), line('M12 12l3 3', 'L', 2.2), circle(10, 10, 3.2, 'B', 'L'), line('M8.6 9.8a1.6 1.6 0 0 1 1.3-1.3', 'P', 0.9)] },
  /** Go To Special: a curved blue arrow jumping to an amber cell. */
  'sheet-audit-icon-goto': { s: [...sheet16(0.5, 0.5, 15, 15), rect(9.5, 9.5, 5, 4, 'a', 'L'), line('M3 5c2-2.5 7-2.5 8 2.5', 'b', 1.3), tip(11.3, 9.2, 80, 2.4)] },
  /** Trace Number: a cell with a number and a dotted blue trail back to its source. */
  'sheet-audit-icon-trace-number': {
    s: [rect(7.5, 8.5, 8, 6, 'G', 'L'), fill('M9.7 10h1.1v3.5H10V11l-.5.3-.3-.6zM12 10.9c0-.6.5-.9 1.1-.9.7 0 1.1.4 1.1.9 0 .5-.3.8-.8 1.2l-.4.4h1.2v.6H12v-.6l1-.9c.3-.3.4-.5.4-.6s-.1-.4-.4-.4-.4.2-.4.4z', 'b'), ...traceCell(0.5, 0.5), line('M3 5v5.5h3', 'b', 1, { strokeDasharray: '1 1', ...BUTT }), tip(7.5, 10.5, 0, 2)],
  },
  /** Watch Window: a window with a blue title bar and an eye. */
  'sheet-audit-icon-watch': {
    s: [...window16(0.5, 1.5, 15, 13), ...eye(8, 9, 5)],
    l: [...window16(1.5, 3.5, 29, 25, true), line('M4.5 6.5h6', 'W', 1.4), ...eye(16, 18, 10), line('M5 25.5h22', 'S', 1.2)],
  },
  /** Model Check: an amber clipboard with a checklist of green ticks. */
  'finance-icon-check': {
    s: [rect(2.5, 2.5, 11, 12, 'a', 'L', { rx: 1 }), rect(4, 4.5, 8, 9, 'P', 'none'), rect(5.5, 1.5, 5, 2.5, 'S', 'L', { rx: 0.5 }), line('M5 7l.8.8 1.4-1.5M5 10.5l.8.8 1.4-1.5', 'g', 1.1, R), line('M8.5 7h2.5M8.5 10.5h2.5', 'S', 1.1)],
    l: [
      rect(4.5, 4.5, 23, 25, 'a', 'L', { rx: 2 }), rect(7.5, 8.5, 17, 18, 'P', 'none', { rx: 0.5 }),
      rect(10.5, 2.5, 11, 5, 'S', 'L', { rx: 1.5 }),
      line('M10 13l1.6 1.6 3-3.2M10 20l1.6 1.6 3-3.2', 'g', 2, R),
      line('M17 13h5M17 20h5', 'S', 1.8),
    ],
  },
  /** Model Map: green, blue and amber sheets joined by lines. */
  'sheet-audit-icon-model-map': {
    s: [line('M4 4.5L12 4.5M4 4.5L8 12', 'L', 1), rect(0.5, 1.5, 6, 5, 'G', 'L'), rect(9.5, 1.5, 6, 5, 'B', 'L'), rect(5, 9.5, 6, 5, 'A', 'L'), line('M1 3.7h5M10 3.7h5M5.5 11.7h5', 'S', 0.6)],
    l: [
      line('M8 8.5h16M8 8.5l8 15M24 8.5l-8 15', 'L', 1.4),
      ...table(1.5, 3.5, 12, 10, 2, 3),
      ...table(18.5, 3.5, 12, 10, 2, 3, { head: 'B' }),
      ...table(10, 19.5, 12, 10, 2, 3, { head: 'A' }),
    ],
  },
  /** Explain Number: a cell with a number and a purple AI sparkle. */
  'ai-explain-number-icon': {
    s: [rect(0.5, 4.5, 11, 8, 'P'), fill('M2.6 6.5h1.2v4.5H2.8V7.6l-.6.3-.3-.7zM5.5 7.7c0-.8.6-1.3 1.4-1.3.9 0 1.4.5 1.4 1.2 0 .6-.3 1-1 1.6l-.5.5h1.5v.9H5.5v-.8l1.3-1.2c.4-.4.5-.6.5-.8s-.2-.5-.5-.5-.5.2-.5.5z', 'b'), sparkle(12, 4.5, 4, 'p'), sparkle(13.5, 12, 1.8, 'p', 'none')],
    l: [
      rect(1.5, 9.5, 21, 15, 'P', 'L', { rx: 1 }),
      fill('M5 13h2.4v9H5.6v-6.7l-1.2.6-.6-1.4zM10.5 15.4c0-1.6 1.2-2.6 2.8-2.6 1.8 0 2.8 1 2.8 2.4 0 1.2-.6 2-2 3.2l-1 1h3V22h-5.6v-1.6l2.6-2.4c.8-.8 1-1.2 1-1.6s-.4-1-1-1-1 .4-1 1z', 'b'),
      line('M18 15.5h2M18 19h2', 'S', 1.4),
      sparkle(24, 8, 7, 'p'),
      sparkle(27.5, 22, 3, 'p'),
      sparkle(12, 28.5, 1.8, 'p', 'none'),
    ],
  },
  /** Audit Model: a sheet under a magnifier with a purple sparkle. */
  'ai-audit-model-icon': {
    s: [...sheet16(0.5, 0.5, 11, 10), line('M12 12l3 3', 'L', 2.2), circle(9.5, 9.5, 3.6, 'P', 'L'), sparkle(9.5, 9.5, 2.6, 'p', 'none')],
    l: [
      ...sheet32(1.5, 2.5, 22, 20),
      line('M24 24l6 6', 'L', 4.4), line('M24 24l6 6', 'S', 2),
      circle(19, 19, 7.5, 'P', 'L', { strokeWidth: 1.5 }),
      sparkle(19, 19, 5, 'p', 'none'),
      sparkle(28, 6, 3, 'p'),
    ],
  },
  /** Calculation Options: a calculator. */
  'sheet-audit-icon-calc': { s: calculator(2.5, 0.5, 11, 15), l: calculator(5.5, 1.5, 21, 29, true) },
  /** Calculate Now: a calculator with a lightning badge. */
  'sheet-audit-icon-calc-now': { s: [...calculator(1.5, 0.5, 10, 13), ...badge(11.5, 11.5, 3.8, 'bolt', 'a')] },
  /** Calculate Sheet: a sheet with a calculator in front. */
  'sheet-audit-icon-calc-sheet': { s: [...sheet16(0.5, 0.5, 11, 10), rect(7.5, 5.5, 8, 10, 'P', 'none'), ...calculator(8.5, 6.5, 7, 9).slice(0, 2), rect(10, 11.5, 1.6, 1.4, 'P', 'none'), rect(12.4, 11.5, 1.6, 1.4, 'a', 'none'), rect(10, 13.5, 4, 0.8, 'P', 'none')] },
  /** Engine Settings: two gears, grey and blue. */
  CalculationOptionsIcon: {
    s: [group({ transform: 'translate(-1.5 -1.5) scale(.8)' }, ...gear16('S').map(([t, a]) => [t, { ...a, strokeWidth: 1.25 }] as Shape)), group({ transform: 'translate(7.5 7.5) scale(.5)' }, ...gear16('b').map(([t, a]) => [t, { ...a, strokeWidth: 2 }] as Shape))],
    l: [group({ transform: 'translate(0 0) scale(1.3)' }, ...gear16('S').map(([t, a]) => [t, { ...a, strokeWidth: 0.77 }] as Shape)), group({ transform: 'translate(15 15) scale(1)' }, ...gear16('b'))],
  },
}

// ------------------------------------------------------------------ Data

/** A database drum at any size: centre x, top y, half-width r, height h. */
const drum = (cx: number, y: number, r: number, h: number, paint: Paint = 'B', bands = 1): Shape[] => {
  const ry = r * 0.42
  return [
    path(`M${cx - r} ${y}v${h}c0 ${ry * 1.3} ${2 * r} ${ry * 1.3} ${2 * r} 0v${-h}`, paint),
    ...Array.from({ length: bands }, (_, i) => line(`M${cx - r} ${y + ((i + 1) * h) / (bands + 1)}c0 ${ry * 1.3} ${2 * r} ${ry * 1.3} ${2 * r} 0`, 'L', 0.8)),
    ['ellipse', { cx, cy: y, rx: r, ry, fill: 'P', stroke: 'L' }] as Shape,
  ]
}
/** A filter funnel at any size: top-left (x, y), width w. */
const funnel = (x: number, y: number, w: number, paint: Paint = 'b'): Shape[] => {
  const k = w / 13
  return [path(`M${x} ${y}h${w}l${-5 * k} ${5.5 * k}v${5 * k}l${-3 * k} ${1.5 * k}V${y + 5.5 * k}z`, paint, 'L', R)]
}
/** Sort letters: A over Z (or Z over A), at the left of a 16 or 32 grid. */
const az = (big: boolean, desc = false): Shape[] => {
  const A = big ? 'M2.5 13.5l3.6-10h2.2l3.6 10H9.6l-.8-2.4H5.6l-.8 2.4zM6.1 9.4h2.2L7.2 5.8z' : 'M1 7l2.1-6h1.3L6.5 7H5.3l-.45-1.4H2.65L2.2 7zM2.95 4.6h1.6l-.8-2.4z'
  const Z = big ? 'M2.8 18.5h8.4v1.8l-5.8 6.4h5.9v1.8H2.6v-1.8l5.8-6.4H2.8z' : 'M1.2 9h5.1v1l-3.6 4h3.7v1H1v-1l3.6-4H1.2z'
  return desc
    ? [group({ transform: `translate(0 ${big ? 15 : 8})` }, fill(A, 'b')), group({ transform: `translate(0 ${big ? -15 : -8})` }, fill(Z, 'L'))]
    : [fill(A, 'b'), fill(Z, 'L')]
}
/** Rows with an outline bracket (Group, Ungroup): the bracket's box shows minus or plus. */
const outline = (glyph: 'minus' | 'plus', big: boolean): Shape[] => big
  ? [
    rect(11.5, 3.5, 18, 25, 'P'), rect(12, 10, 17, 11, 'G', 'none'), line('M11.5 9.5h18M11.5 15.5h18M11.5 21.5h18', 'S'), line('M11.5 9.5h18M11.5 21.5h18', 'g'), rect(11.5, 3.5, 18, 25, 'none'),
    line('M6 9.5v12h4', 'L', 1.6), line('M6 9.5h4', 'L', 1.6),
    rect(1.5, 22.5, 9, 7, 'P', 'L', { rx: 1 }), line(glyph === 'minus' ? 'M3.5 26h5' : 'M3.5 26h5M6 23.5v5', 'b', 1.6),
  ]
  : [
    rect(5.5, 1.5, 10, 13, 'P'), rect(6, 5, 9, 5, 'G', 'none'), line('M5.5 4.5h10M5.5 7.5h10M5.5 10.5h10', 'S'), line('M5.5 4.5h10M5.5 10.5h10', 'g'), rect(5.5, 1.5, 10, 13, 'none'),
    line('M2.5 4.5v6h2M2.5 4.5h2', 'L', 1),
    rect(0.5, 10.5, 4, 4, 'P', 'L'), line(glyph === 'minus' ? 'M1.5 12.5h2' : 'M1.5 12.5h2M2.5 11.5v2', 'b', 1),
  ]
/** A bell (alerts). */
const bell16 = (): Shape[] => [
  path('M8 1.8a4 4 0 0 1 4 4v3.4l1.6 2.3H2.4L4 9.2V5.8a4 4 0 0 1 4-4z', 'a', 'L', R),
  path('M6.3 12.5a1.7 1.7 0 0 0 3.4 0', 'S', 'L'),
  line('M6 4.5a2 2 0 0 1 1.5-1', 'A', 1),
]
/** A side panel: a window frame, blue header, list rows with little icons. */
const panel16 = (row: (y: number) => Shape[]): Shape[] => [
  rect(1.5, 1.5, 13, 13, 'P', 'L', { rx: 1 }),
  path('M1.5 4.5V2.5a1 1 0 0 1 1-1h11a1 1 0 0 1 1 1v2z', 'b', 'L'),
  ...row(6), ...row(9.5),
  line('M7 7.5h5.5M7 11h4', 'S', 1.2),
]
/** A small globe: blue sea, green land. */
const globe = (cx: number, cy: number, r: number): Shape[] => [
  circle(cx, cy, r, 'b'),
  path(`M${cx - r * 0.6} ${cy - r * 0.6}c${r * 0.5} ${r * 0.1} ${r * 0.7} ${r * 0.5} ${r * 0.4} ${r * 0.9}s${-r * 0.1} ${r * 0.7} ${r * 0.3} ${r * 1.1}c${-r * 0.6} ${-r * 0.1} ${-r * 1} ${-r * 0.6} ${-r * 1.05} ${-r * 1.1}z`, 'g', 'none'),
  path(`M${cx + r * 0.2} ${cy - r * 0.95}c${r * 0.2} ${r * 0.4} ${r * 0.7} ${r * 0.3} ${r * 0.75} ${r * 0.75}c${-r * 0.2} ${r * 0.3} ${-r * 0.6} ${r * 0.2} ${-r * 0.75} ${r * 0.6}c${-r * 0.2} ${-r * 0.3} ${-r * 0.2} ${-r * 0.9} 0 ${-r * 1.35}z`, 'g', 'none'),
  circle(cx, cy, r, 'none'),
]
/** A rising stock line with an arrow on a card. */
const stocks = (big: boolean): Shape[] => big
  ? [
    rect(2.5, 4.5, 27, 23, 'P', 'L', { rx: 1.5 }),
    line('M6.5 8v16h20', 'L'),
    rect(9.5, 15.5, 3, 6, 'r', 'L'), line('M11 13.5v2M11 21.5v1.5', 'L'),
    rect(15.5, 12.5, 3, 6, 'g', 'L'), line('M17 10.5v2M17 18.5v2', 'L'),
    line('M8 20l6-5 4 2 7-8', 'b', 2, R), tip(27, 7, -50, 4),
  ]
  : [rect(1.5, 2.5, 13, 11, 'P', 'L', { rx: 1 }), rect(4.5, 7.5, 2, 3.5, 'r', 'L'), rect(8, 5.5, 2, 3.5, 'g', 'L'), line('M3 11l3.5-3 2 1 4-4.5', 'b', 1.2, R), tip(13.5, 3.8, -48, 2.4)]

const DATA: Record<string, IconArt> = {
  /** Get Data: a database drum with a green arrow into a sheet. */
  'connections-icon-get': {
    s: [...drum(5, 2.5, 4, 8), ...table(8.5, 7.5, 7, 7, 2, 3), line('M7.5 6.5h3.5v1', 'g', 1.3), tip(11, 8.8, 90, 2.2, 'g')],
    l: [
      ...drum(10, 4, 8, 17, 'B', 2),
      ...table(15.5, 14.5, 15, 15, 3, 4),
      line('M14 10.5h7.5v1.5', 'g', 2.4), tip(21.5, 15, 90, 4, 'g'),
    ],
  },
  /** From Table/Range: a table with a blue arrow out. */
  'query-icon-table': { s: [...table(0.5, 1.5, 11, 10, 2, 4), ...badge(11.5, 11.5, 3.8, 'arrow', 'b')] },
  /** From Connection: a drum with a blue chain link. */
  'query-icon-connection': { s: [...drum(6, 2.5, 4.5, 8), circle(11.5, 11.5, 4.3, 'P', 'none'), ...chain(11.5, 11.5, 0.62)] },
  /** Clean by Example: a column of cells, one amber example, and a magic wand. */
  'query-icon-example': {
    s: [rect(0.5, 1.5, 6, 13, 'P'), line('M.5 4.5h6M.5 7.5h6M.5 11h6', 'S'), rect(1, 2, 5, 2.5, 'A', 'none'), line('M.5 4.5h6', 'a'), rect(0.5, 1.5, 6, 13, 'none'), line('M8.5 14.5l5-5', 'L', 2.2), line('M8.5 14.5l5-5', 'S', 0.8), sparkle(13, 4, 3, 'a')],
  },
  /** Refresh All: a drum with green round arrows. */
  'connections-icon-refresh': {
    s: [...drum(6, 2.5, 4.5, 8), ...badge(11.5, 11.5, 3.8, 'refresh', 'g')],
    l: [...drum(12, 4, 9, 17, 'B', 2), ...badge(24, 24, 7, 'refresh', 'g')],
  },
  /** Queries: a pane listing tables. */
  'query-icon-panel': { s: panel16((y) => [rect(3.5, y, 2.5, 2, 'G', 'g')]) },
  /** Connections: a pane listing drums. */
  'connections-icon-panel': { s: panel16((y) => [path(`M3.5 ${y}v2c0 .5 2.5 .5 2.5 0v-2`, 'B', 'L'), ['ellipse', { cx: 4.75, cy: y, rx: 1.25, ry: 0.5, fill: 'P', stroke: 'L' }] as Shape]) },
  /** Edit Links: a chain link with a pencil. */
  'links-edit-icon': { s: [...chain(6.5, 6.5, 0.8), ...pencil16(0, 0)] },
  /** Edit Query: a table with a pencil. */
  'query-icon-edit': { s: [...table(0.5, 1.5, 11, 10, 2, 4), ...pencil16(0, 0)] },
  /** Refresh Queries: a table with green round arrows. */
  'query-icon-refresh': { s: [...table(0.5, 1.5, 11, 10, 2, 4), ...badge(11.5, 11.5, 3.8, 'refresh', 'g')] },
  /** Stocks: a small price chart with a rising blue arrow. */
  'linked-icon-stocks': { s: stocks(false), l: stocks(true) },
  /** Geography: a globe. */
  'linked-icon-geography': { s: [...globe(8, 8, 6.5), line('M1.5 8h13', 'P', 0.6, { opacity: 0.6 })] },
  /** Refresh Types: a globe with green round arrows. */
  'linked-icon-refresh': { s: [...globe(6.5, 6.5, 5.5), ...badge(11.5, 11.5, 3.8, 'refresh', 'g')] },
  /** Data Selector: a list card with ticks beside chosen rows. */
  'linked-selector-icon': {
    s: [rect(1.5, 1.5, 13, 13, 'P', 'L', { rx: 1 }), rect(2, 6, 12, 3, 'B', 'none'), line('M3 4l.8.8 1.4-1.5M3 7.5l.8.8 1.4-1.5', 'g', 1, R), circle(4, 11.5, 0.9, 'S', 'none'), line('M7 4h5M7 11.5h4', 'S', 1), line('M7 7.5h5', 'b', 1)],
  },
  /** Sort: A over Z with a blue down arrow. */
  AscendingIcon: {
    s: [...az(false), line('M11.5 1.5v11', 'b', 1.4), tip(11.5, 15, 90, 2.8)],
    l: [...az(true), line('M22 3v22', 'b', 2.6), tip(22, 30, 90, 5.5), line('M26.5 6h3M26.5 11h3', 'S', 1.6)],
  },
  /** Filter: a blue funnel over table rows. */
  FilterIcon: {
    s: funnel(1.5, 2.5, 13),
    l: [
      ...table(1.5, 14.5, 17, 15, 2, 4),
      ...funnel(12.5, 2.5, 18),
      path('M15 3.5h13', 'none', 'B', { strokeWidth: 1.4 }),
    ],
  },
  /** Custom Sort: bars of falling length with up and down arrows. */
  'sheet-tools-icon-sort': {
    s: [rect(0.5, 1.5, 9, 3, 'b'), rect(0.5, 6.5, 6.5, 3, 'g'), rect(0.5, 11.5, 4, 3, 'a'), line('M12.5 2v11', 'b', 1.2), tip(12.5, 15, 90, 2.4), tip(12.5, 0.5, -90, 2.4)],
  },
  /** Advanced filter: a funnel with a gear. */
  'sheet-tools-icon-filter': { s: [...funnel(0.5, 1.5, 11), group({ transform: 'translate(7.5 7.5) scale(.5)' }, ...gear16('S').map(([t, a]) => [t, { ...a, strokeWidth: 2 }] as Shape))] },
  /** Table: a banded table with a green header. */
  TableIcon: { s: table(1.5, 1.5, 13, 13, 3, 5, { band: true }), l: [...table(2.5, 3.5, 27, 25, 3, 5, { band: true }), rect(3, 4, 26, 4.5, 'g', 'none'), line('M11.5 4v4.5M20.5 4v4.5', 'W', 1, { opacity: 0.7 }), rect(2.5, 3.5, 27, 25, 'none')] },
  /** Text to Columns: a cell of text split by a blue arrow into two columns. */
  'sheet-tools-icon-split': {
    s: [rect(0.5, 4.5, 6, 7, 'P'), line('M2 7h3M2 9h2', 'b', 1), line('M7 8h1.6', 'b', 1.2), tip(10.2, 8, 0, 2.2), rect(10.5, 2.5, 5, 11, 'P'), line('M13 2.5v11', 'g'), line('M10.5 5.5h5M10.5 8.5h5', 'S'), rect(10.5, 2.5, 5, 11, 'none')],
    l: [
      rect(1.5, 9.5, 12, 13, 'P'), line('M4 13.5h7M4 17h4M4 20h6', 'b', 1.4),
      line('M14.5 16h3', 'b', 2), tip(20.5, 16, 0, 3.8),
      rect(21.5, 4.5, 9, 23, 'P'), rect(22, 5, 8, 3.5, 'G', 'none'), line('M26 4.5v23', 'g'), line('M21.5 8.5h9', 'g'), line('M21.5 14.5h9M21.5 20.5h9', 'S'), rect(21.5, 4.5, 9, 23, 'none'),
    ],
  },
  /** Flash Fill: a column being filled, with an amber lightning bolt. */
  'sheet-tools-icon-flash': {
    s: [rect(0.5, 1.5, 7, 13, 'P'), line('M.5 4.5h7M.5 7.5h7M.5 10.5h7', 'S'), rect(1, 2, 6, 2.5, 'G', 'none'), rect(1, 5, 6, 2.5, 'G', 'none'), rect(0.5, 1.5, 7, 13, 'none'), path('M12.5 1L8.5 8.5h3l-1.3 6.5 5-8.5h-3z', 'a', 'L', R)],
  },
  /** Remove Duplicates: two identical rows, the second crossed out in red. */
  'sheet-tools-icon-duplicates': { s: [rect(0.5, 1.5, 12, 4, 'G'), line('M2.5 3.5h7', 'g', 1), rect(0.5, 6.5, 9, 4, 'G'), line('M2.5 8.5h5', 'g', 1), ...badge(11.5, 11.5, 3.8, 'cross', 'r')] },
  /** Fill Preview: a filling column with an eye. */
  'sheet-tools-icon-flash-preview': {
    s: [rect(0.5, 1.5, 7, 9, 'P'), line('M.5 4.5h7M.5 7.5h7', 'S'), rect(1, 2, 6, 2.5, 'G', 'none'), rect(0.5, 1.5, 7, 9, 'none'), path('M11.5.5L8.5 6h2.3l-1 4.5 3.7-6h-2.3z', 'a', 'L', R), ...eye(10.5, 12.5, 4.5)],
  },
  /** Consolidate: two small sheets combining into one. */
  'sheet-tools-icon-consolidate': {
    s: [rect(0.5, 0.5, 5, 4, 'G'), rect(10.5, 0.5, 5, 4, 'G'), line('M3 5l3.2 3.2M13 5L9.8 8.2', 'b', 1), ...table(4.5, 8.5, 7, 7, 2, 3)],
  },
  /** Totals Row: a table whose last row is an amber totals row with a sum sign. */
  'suggest-totals-icon': {
    s: [...table(1.5, 1.5, 13, 13, 2, 4), rect(2, 11, 12, 3, 'A', 'none'), line('M1.5 11h13', 'a'), line('M10.5 11.8h-2l1 .9-1 .9h2', 'o', 0.9, R), rect(1.5, 1.5, 13, 13, 'none')],
  },
  /** Data Validation: a cell list with a green tick and a red cross. */
  DataValidationIcon: {
    s: [rect(0.5, 1.5, 9, 5, 'P'), rect(0.5, 9.5, 9, 5, 'P'), line('M2 4h5M2 12h4', 'S', 1.2), ...badge(12.5, 4, 3, 'check', 'g'), ...badge(12.5, 12, 3, 'cross', 'r')],
    l: [
      rect(1.5, 3.5, 17, 10, 'P'), rect(1.5, 18.5, 17, 10, 'P'),
      line('M4.5 8.5h10M4.5 23.5h7', 'S', 1.8),
      rect(14.5, 18.5, 4, 10, 'S'), path('M15.3 22.7l1.2 1.5 1.2-1.5z', 'L', 'none'),
      ...badge(25, 8.5, 5.5, 'check', 'g'), ...badge(25, 23.5, 5.5, 'cross', 'r'),
    ],
  },
  /** Conditional formatting: a grid of cells coloured by value. */
  ConditionsDoubleIcon: {
    s: [
      rect(1.5, 1.5, 13, 13, 'P'),
      rect(2, 2, 4, 4, 'g', 'none'), rect(6, 2, 4.5, 4, 'a', 'none'), rect(10.5, 2, 3.5, 4, 'r', 'none'),
      rect(2, 6, 4, 4.5, 'a', 'none'), rect(6, 6, 4.5, 4.5, 'g', 'none'),
      rect(10.5, 10.5, 3.5, 3.5, 'g', 'none'), rect(2, 10.5, 4, 3.5, 'r', 'none'),
      line('M6 1.5v13M10.5 1.5v13M1.5 6h13M1.5 10.5h13', 'L', 0.6, { opacity: 0.55 }),
      rect(1.5, 1.5, 13, 13, 'none'),
    ],    l: [
      rect(2.5, 3.5, 27, 25, 'P'),
      rect(3, 4, 8.5, 8, 'g', 'none'), rect(11.5, 4, 9, 8, 'a', 'none'), rect(20.5, 4, 8.5, 8, 'r', 'none'),
      rect(3, 12, 8.5, 8, 'a', 'none'), rect(11.5, 12, 9, 8, 'g', 'none'),
      rect(20.5, 20, 8.5, 8, 'g', 'none'), rect(3, 20, 8.5, 8, 'r', 'none'),
      line('M11.5 3.5v25M20.5 3.5v25M2.5 12h27M2.5 20h27', 'L', 1, { opacity: 0.55 }),
      rect(2.5, 3.5, 27, 25, 'none'),
    ],
  },
  /** What-If Analysis: a table and a blue question badge. */
  'sheet-whatif-icon': {
    s: [...table(0.5, 1.5, 11, 10, 2, 4), ...badge(11.5, 11.5, 3.8, 'question', 'b')],
    l: [...table(1.5, 3.5, 23, 21, 3, 5), ...badge(24, 24, 7, 'question', 'b')],
  },
  /** Forecast Sheet: a solid green history line running on into a dashed blue forecast with its band. */
  'sheet-forecast-icon': {
    s: [path('M8.5 7L15 2.5v8z', 'B', 'none'), line('M1 12l2.5-3 2 1.5 3-3.5', 'g', 1.4, R), line('M8.5 7l6.5-.5', 'b', 1.2, { strokeDasharray: '1.5 1', ...BUTT }), line('M1 14.5h14', 'L'), line('M8.5 2v12.5', 'S', 1, { strokeDasharray: '1 1', ...BUTT })],
  },
  /** Data Tables: two tables, one behind the other. */
  'sheet-data-icon': { s: [...table(4.5, 0.5, 11, 9, 2, 3), ...table(0.5, 5.5, 11, 10, 2, 3)], l: [...table(9.5, 2.5, 21, 17, 3, 3), ...table(1.5, 11.5, 21, 18, 3, 4)] },
  /** Relationships: two tables joined by a line between key columns. */
  'sheet-data-model-icon': { s: [...table(0.5, 0.5, 7, 8, 1, 3), ...table(8.5, 7.5, 7, 8, 1, 3), line('M4 9v3.5h4.5', 'b', 1.2), circle(4, 9.5, 1, 'b', 'none'), circle(8.5, 12.5, 1, 'b', 'none')] },
  /** Export Parquet: a columnar file with an orange arrow out. */
  'bigsheet-export-icon': {
    s: [...doc16(), rect(5, 6, 2, 7, 'B', 'none'), rect(7.5, 6, 2, 7, 'G', 'none'), path('M8.5 10h3V8l3.8 3.5-3.8 3.5v-2h-3z', 'o', 'L', R)],
  },
  /** Open Data Sheet: an open folder with a green sheet. */
  'bigsheet-open-icon': { s: [...folderOpen16(), rect(4.5, 6, 7, 1.5, 'G', 'none'), line('M4.5 7.5h7', 'g', 0.8)] },
  /** To Data Sheet: a table becoming a database drum. */
  'bigsheet-convert-icon': { s: [...table(0.5, 0.5, 7, 7, 2, 3), line('M4 9v3h2', 'b', 1.1), tip(8, 12, 0, 2), ...drum(12, 7.5, 3.5, 6)] },
  /** Import File: a drum with a green arrow in. */
  'sheet-data-import-icon': { s: [...drum(6, 2.5, 4.5, 8), ...badge(11.5, 11.5, 3.8, 'down', 'g')] },
  /** Group: rows held by an outline bracket with a minus box. */
  'sheet-tools-icon-group': { s: outline('minus', false), l: outline('minus', true) },
  /** Ungroup: rows with a plus box. */
  'sheet-tools-icon-ungroup': { s: outline('plus', false) },
  /** Subtotal: rows with amber subtotal rows and a sum sign. */
  'sheet-tools-icon-subtotal': {
    s: [rect(4.5, 1.5, 11, 13, 'P'), line('M4.5 4.5h11M4.5 10.5h11', 'S'), rect(5, 7.5, 10, 3, 'A', 'none'), rect(5, 11, 10, 3.5, 'A', 'none'), line('M4.5 7.5h11M4.5 10.5h11', 'a'), rect(4.5, 1.5, 11, 13, 'none'), line('M3.5 2h-3l1.6 2.5L.5 7h3', 'b', 1, R)],
  },
  /** Data Analysis: chart bars under a magnifier. */
  'sheet-analysis-data-icon': {
    s: [rect(0.5, 6.5, 2.5, 7, 'b'), rect(3.5, 3.5, 2.5, 10, 'g'), rect(6.5, 8.5, 2.5, 5, 'a'), line('M0 13.5h9'), line('M13 13l2.5 2.5', 'L', 2), circle(11, 11, 3, 'B', 'L'), line('M9.7 10.6a1.4 1.4 0 0 1 1.1-1.1', 'P', 0.9)],
    l: [
      rect(1.5, 13.5, 5, 13, 'b'), rect(7.5, 6.5, 5, 20, 'g'), rect(13.5, 16.5, 5, 10, 'a'), line('M0 26.5h19', 'L', 1.4),
      line('M25 25l5.5 5.5', 'L', 4.4), line('M25 25l5.5 5.5', 'S', 2),
      circle(21.5, 21.5, 6, 'B', 'L', { strokeWidth: 1.5 }),
      line('M18.6 20.8a3 3 0 0 1 2.2-2.2', 'P', 1.4),
    ],
  },
  /** Solver: a red and white target with a blue arrow in its centre. */
  'sheet-analysis-solver-icon': {
    s: [circle(7, 9, 6, 'r'), circle(7, 9, 4, 'P'), circle(7, 9, 2, 'r'), line('M7 9l6.5-6.5', 'L', 1.2), path('M13.5 2.5l-.2-2 2.2 2.2-2 .2z', 'b', 'L', R), tip(7.2, 8.8, 135, 2.2, 'L')],
  },
  /** Schedules: a calendar with a clock. */
  'schedules-icon': {
    s: [...calendar(0.5, 2.5, 11, 10, 'b'), circle(11.5, 11.5, 4, 'P'), line('M11.5 9.3v2.2l1.5 1', 'g', 1.1, R)],
    l: [
      ...calendar(1.5, 4.5, 22, 20, 'b', true),
      circle(23, 23, 7.5, 'P', 'L', { strokeWidth: 1.5 }),
      line('M23 17.5v1M28.5 23h-1M23 28.5v-1M17.5 23h1', 'S', 1.2),
      line('M23 19.5V23l2.5 2', 'g', 1.8, R),
    ],
  },
  /** Alerts: an amber bell with a red dot. */
  'alerts-icon': { s: [...bell16(), circle(12.5, 3.5, 2.3, 'r', 'P')] },
  /** Find & Replace: a magnifier over a page with a highlighted word. */
  SearchIcon: {
    s: [...page(1.5, 0.5, 9, 11, 3), rect(3, 5, 5, 2, 'A', 'none'), line('M3 9h4', 'S'), line('M12 12l3 3', 'L', 2.2), circle(10, 10, 3.2, 'B', 'L'), line('M8.6 9.8a1.6 1.6 0 0 1 1.3-1.3', 'P', 0.9)],
    l: [
      ...page(2.5, 1.5, 19, 24, 5),
      rect(5.5, 9, 10, 3.5, 'A', 'none'), line('M5.5 15.5h9M5.5 19h6', 'S', 1.4),
      ...magnifier32(20, 19, 7),
    ],
  },
}

// ------------------------------------------------------------------ Excel's own buttons (src/univer/ribbon-arrange.ts)

/** A grid of cells with one of them marked, for Home › Cells. */
const cells = (big: boolean, mark: Paint, soft: Paint): Shape[] => big
  ? [...table(2.5, 3.5, 27, 25, 3, 3), rect(11.5, 12, 9, 8, soft, mark, { strokeWidth: 1.6 })]
  : [...table(1.5, 1.5, 13, 13, 3, 3), rect(5.5, 5.5, 5, 5, soft, mark, { strokeWidth: 1.2 })]
/** The summation sign. */
const sigma = (big: boolean): Shape => big
  ? line('M24 9v-4.5H8l9 11.5-9 11.5h16V23', 'b', 3.2, R)
  : line('M12 4.5v-2H4l4.5 5.5L4 13.5h8v-2', 'b', 1.8, R)

const EXCEL: Record<string, IconArt> = {
  // Home
  /** Comma style: a thousands separator between two noughts. */
  'xl-comma-icon': {
    s: [
      ['ellipse', { cx: 3.5, cy: 7, rx: 2, ry: 3.5, fill: 'none', stroke: 'L', strokeWidth: 1.3 }],
      ['ellipse', { cx: 12.5, cy: 7, rx: 2, ry: 3.5, fill: 'none', stroke: 'L', strokeWidth: 1.3 }],
      fill('M7 9.5h2.1v1.7l-1.5 3.3h-1l.7-3.3H7z', 'b'),
    ],
  },
  /** Format as Table: a banded table and a paint brush. */
  'xl-format-table-icon': {
    s: [...table(0.5, 1.5, 11, 11, 3, 4, { band: true }), circle(11, 10.5, 4.6, 'P', 'none'), group({ transform: 'translate(6.2 5.6) scale(.62)' }, ...brush16())],
    l: [
      ...table(1.5, 3.5, 23, 22, 3, 5, { band: true }), rect(2, 4, 22, 4, 'g', 'none'), rect(1.5, 3.5, 23, 22, 'none'),
      circle(22.5, 22, 8.5, 'P', 'none'), group({ transform: 'translate(13.5 12.5) scale(1.15)' }, ...brush16()),
    ],
  },
  'xl-insert-cells-icon': { s: [...cells(false, 'g', 'G'), ...badge(11.5, 11.5, 3.8, 'plus', 'g')], l: [...cells(true, 'g', 'G'), ...badge(24, 24, 7.5, 'plus', 'g')] },
  'xl-delete-cells-icon': { s: [...cells(false, 'r', 'P'), ...badge(11.5, 11.5, 3.8, 'cross', 'r')], l: [...cells(true, 'r', 'P'), ...badge(24, 24, 7.5, 'cross', 'r')] },
  /** Format (rows, columns, sheet): cells and a gear. */
  'xl-format-cells-icon': {
    s: [...cells(false, 'b', 'B'), circle(11.5, 11.5, 4.4, 'P', 'none'), group({ transform: 'translate(7 7) scale(.56)' }, ...gear16('S'))],
    l: [...cells(true, 'b', 'B'), circle(23.5, 23.5, 8.2, 'P', 'none'), group({ transform: 'translate(15 15) scale(1.06)' }, ...gear16('S'))],
  },
  'xl-autosum-icon': { s: [sigma(false)], l: [sigma(true)] },
  /** Fill: the top cell copied down. */
  'xl-fill-icon': { s: [rect(2.5, 1.5, 11, 13, 'P'), rect(3, 2, 10, 3.5, 'G', 'none'), line('M2.5 5.5h11', 'g'), line('M8 7v4.5', 'b', 1.4), tip(8, 13.8, 90, 2.6)] },
  /** Clear: an eraser over a line. */
  'xl-clear-icon': {
    s: [line('M5 14.5h9.5', 'S', 1.2), group({ transform: 'rotate(-45 8 8)' }, rect(2.5, 5.25, 11, 5.5, 'P', 'L', { rx: 0.8 }), rect(2.5, 5.25, 4.6, 5.5, 'r', 'L', { rx: 0.8 }))],
  },
  /** Sort & Filter: A over Z beside a funnel. */
  'xl-sort-filter-icon': {
    s: [...az(false), ...funnel(8, 4.5, 7.5)],
    l: [...az(true), ...funnel(14.5, 9.5, 16)],
  },
  /** Find & Select: a magnifier over a selected range. */
  'xl-find-select-icon': {
    s: [rect(1.5, 8.5, 7, 6, 'G', 'g', { strokeDasharray: '1.6 1' }), ...magnifier16(8.5, 6, 4)],
    l: [rect(2.5, 16.5, 14, 12, 'G', 'g', { strokeDasharray: '3 2', strokeWidth: 1.5 }), ...magnifier32(17, 12, 8)],
  },
  // Insert
  /** Recommended Charts: a chart with a tick. */
  'xl-recommended-charts-icon': {
    s: [rect(1.5, 2.5, 13, 12, 'P', 'L', { rx: 1 }), rect(3.5, 9.5, 2.5, 3, 'b', 'L'), rect(7, 7.5, 2.5, 5, 'g', 'L'), line('M3 12.5h10.5', 'S'), ...badge(12, 4.5, 3.6, 'check', 'g')],
    l: [
      rect(2.5, 6.5, 27, 23, 'P', 'L', { rx: 2 }),
      rect(6.5, 19.5, 5, 7, 'b'), rect(13.5, 14.5, 5, 12, 'g'), rect(20.5, 18.5, 5, 8, 'a'), line('M5 26.5h22', 'S'),
      ...badge(24.5, 8.5, 6.5, 'check', 'g'),
    ],
  },
  /** PivotChart: a pivot table with chart bars. */
  'sheet-data-pivot-chart-icon': {
    s: [...table(1.5, 1.5, 13, 13, 3, 3, { col: 'G' }), rect(6, 6, 9.5, 9.5, 'P', 'none'), rect(6.5, 10.5, 2.5, 4, 'b', 'L'), rect(9.5, 7.5, 2.5, 7, 'g', 'L'), rect(12.5, 9.5, 2.5, 5, 'a', 'L')],
    l: [
      ...table(2.5, 3.5, 27, 25, 4, 4, { col: 'G' }), rect(11, 11, 19.5, 18.5, 'P', 'none'),
      rect(12.5, 20.5, 5, 8, 'b'), rect(18.5, 13.5, 5, 15, 'g'), rect(24.5, 17.5, 5, 11, 'a'),
    ],
  },
  /** Header & Footer: a page with a band at the top and at the bottom. */
  'print-header-footer-icon': {
    s: [...page16(), rect(5, 4, 3.5, 1.5, 'b', 'none'), line('M5.5 8h5M5.5 10h5', 'S'), rect(5, 12, 6, 1.5, 'b', 'none')],
    l: [...page32(), rect(9.5, 6.5, 8, 3, 'b', 'none'), line('M9.5 13.5h13M9.5 16.5h13M9.5 19.5h13', 'S', 1.4), rect(9.5, 23.5, 13, 3, 'b', 'none')],
  },
  // Page Layout
  /** Background: a picture behind the grid. */
  'xl-background-icon': {
    s: [...picture(1.5, 2.5, 13, 11), line('M5.5 2.5v11M10.5 2.5v11M1.5 6.5h13M1.5 10.5h13', 'P', 0.8, { opacity: 0.85 }), rect(1.5, 2.5, 13, 11, 'none')],
    l: [...picture(2.5, 4.5, 27, 23), line('M11.5 4.5v23M20.5 4.5v23M2.5 12.5h27M2.5 20.5h27', 'P', 1.2, { opacity: 0.85 }), rect(2.5, 4.5, 27, 23, 'none')],
  },
  // Formulas
  /** Insert Function: fx with a plus. */
  'xl-insert-function-icon': {
    s: [fx(1.5, 2, 1.25, 'b', 1.6), ...badge(11.5, 11.5, 3.8, 'plus', 'g')],
    l: [rect(2.5, 3.5, 27, 25, 'P', 'L', { rx: 1.5 }), rect(3, 4, 26, 4, 'B', 'none'), line('M2.5 8.5h27'), fx(7, 11.5, 2, 'b', 2.6), ...badge(24, 24, 7.5, 'plus', 'g')],
  },
  'sheet-audit-icon-define-name': { s: [...tag(0.5, 6, 9, 6), ...badge(11.5, 11.5, 3.8, 'plus', 'g')] },
  // Data
  'xl-filter-clear-icon': { s: [...funnel(0.5, 1.5, 12), ...badge(11.5, 11.5, 3.8, 'cross', 'r')] },
  'xl-filter-reapply-icon': { s: [...funnel(0.5, 1.5, 12), ...badge(11.5, 11.5, 3.8, 'refresh', 'g')] },
  /** Show Detail / Hide Detail: rows opening out of, or folding into, their summary row. */
  'sheet-tools-icon-show-detail': {
    s: [rect(4.5, 1.5, 11, 13, 'P'), rect(5, 5, 10, 5, 'G', 'none'), line('M4.5 4.5h11M4.5 10.5h11', 'g'), line('M4.5 7.5h11', 'S'), rect(4.5, 1.5, 11, 13, 'none'), line('M2 5v4.5', 'b', 1.3), tip(2, 11.5, 90, 2.4), tip(2, 3, 270, 2.4)],
  },
  'sheet-tools-icon-hide-detail': {
    s: [rect(4.5, 1.5, 11, 13, 'P'), rect(5, 6.5, 10, 2.5, 'G', 'none'), line('M4.5 6.5h11M4.5 9.5h11', 'g'), rect(4.5, 1.5, 11, 13, 'none'), line('M2 1.5v3', 'b', 1.3), tip(2, 6.5, 90, 2.4), line('M2 14.5v-3', 'b', 1.3), tip(2, 9.5, 270, 2.4)],
  },
  // View
  'print-normalview-icon': { s: sheet16(1.5, 1.5, 13, 13), l: sheet32(2.5, 3.5, 27, 25) },
  ZoomInIcon: { s: [...magnifier16(6.5, 6.5, 4.5), line('M4.5 6.5h4M6.5 4.5v4', 'b', 1.3)], l: [...magnifier32(13, 13, 9), line('M8.5 13h9M13 8.5v9', 'b', 2.4)] },
  /** Zoom to 100%: a magnifier showing 1. */
  'xl-zoom-100-icon': {
    s: [...magnifier16(6.5, 6.5, 4.5), line('M5.4 5.4l1.4-1v4.4', 'b', 1.4, R)],
    l: [...magnifier32(13, 13, 9), line('M10.5 10.8l3-2.3v9.5M10.5 18h6', 'b', 2.4, R)],
  },
  /** Formula Bar: a bar with fx and the formula's text. */
  'xl-formula-bar-icon': { s: [rect(0.5, 4.5, 15, 7, 'P', 'L', { rx: 1 }), fx(2, 5.8, 0.68, 'b', 1.1), line('M8.5 8h5', 'S', 1.2)] },
}

/** Keys the two batches each left to the other: hyperlink (cell menu) and sheet background (View). */
const SHARED: Record<string, IconArt> = {
  LinkIcon: { s: [...chain(8, 8, 1)], l: [...chain(16, 16, 2)] },
  AddImageIcon: { s: [...picture(0.5, 1.5, 12, 9), ...badge(11.5, 11.5, 3.8, 'plus', 'g')], l: [...picture(1.5, 3.5, 24, 18), ...badge(23.5, 23.5, 7, 'plus', 'g')] },
}

export const ART_TABS_A: Record<string, IconArt> = { ...INSERT, ...PAGE_LAYOUT, ...FORMULAS, ...DATA, ...SHARED, ...EXCEL }

