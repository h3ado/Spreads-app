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
  circle, doc16, doc32, drum16, fill, folderOpen16, funnel16, gear16, group, line, magnifier16, magnifier32, path, pencil16, rect, sheet16, sheet32, sparkle,
  type IconArt, type Paint, type Shape,
} from './kit'

// ------------------------------------------------------------------ local building blocks

const R = { strokeLinejoin: 'round' } as const
const BUTT = { strokeLinecap: 'butt' } as const

/** An arrowhead (filled triangle) whose tip is at (x, y), pointing at `angle` degrees (0 = right, 90 = down). */
const tip = (x: number, y: number, angle: number, s = 2.4, paint: Paint = 'b'): Shape =>
  group({ transform: `translate(${x} ${y}) rotate(${angle})` }, fill(`M0 0L${-s} ${-s * 0.75}V${s * 0.75}z`, paint))

/** A table: frame, tinted header row, grid lines (nc columns, nr rows including the header). */
const table = (x: number, y: number, w: number, h: number, nc: number, nr: number, o: { head?: Paint; body?: Paint; col?: Paint; band?: boolean } = {}): Shape[] => {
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
const page = (x: number, y: number, w: number, h: number, f = 3, paint: Paint = 'P'): Shape[] => [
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
  refresh: 'M0 -2.2A2.2 2.2 0 1 1 -2.2 0',
  question: 'M-1.3 -1.1a1.35 1.35 0 1 1 1.9 1.2c-.45.25-.6.5-.6 1',
  info: 'M0 -.5v2.6',
  bang: 'M0 -2.2v2.4',
} as const
type Glyph = keyof typeof GLYPHS | 'bolt' | 'clock'

/** A round badge with a glyph, centre (cx, cy), radius r (3.8 at 16 px, 7.5 at 32 px), cut out of what is behind by a paper ring. */
const badge = (cx: number, cy: number, r: number, glyph: Glyph, paint: Paint = 'g'): Shape[] => {
  const k = r / 3.8
  const g: Shape[] = []
  if (glyph === 'bolt') g.push(fill('M.7 -2.7L-1.7 .5h1.6l-.6 2.3 2.5-3.3H.2z', 'W'))
  else if (glyph === 'clock') g.push(line('M0 -2v2l1.4 1', 'W', 1.1, R))
  else g.push(line(GLYPHS[glyph], 'W', 1.3, R))
  if (glyph === 'refresh') g.push(fill('M-2.2 -2.3l1.5 2h-3z', 'W'))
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
      fill('M4.2 11.2l2.3-6.4h1.3l2.3 6.4H8.9l-.5-1.4H5.9l-.5 1.4zM6.25 8.7h1.8l-.9-2.6z', 'L'),
      line('M10.5 10.5h1.5', 'S', 1.2),
      ...[[2.5, 2.5], [13.5, 2.5], [2.5, 13.5], [13.5, 13.5]].map(([x, y]) => rect(x - 1.5, y - 1.5, 3, 3, 'b', 'P', { strokeWidth: 0.8 })),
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
      line('M3 12.5h10.5', 'L'),
      line('M3.5 6l3.5-2.5 3 1.5 3.5-2.5', 'r', 1.1, R),
    ],
    l: [
      rect(2.5, 3.5, 27, 25, 'P', 'L', { rx: 1.5 }),
      line('M6.5 8.5v16h20', 'L'),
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
      line('M11 14.5h7M11 20.5h5', 'L', 1.2),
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
      line('M4.5 10.5h9', 'L', 1.6),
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
      line('M2.5 7h5M2.5 9.5h6M2.5 12.5h4', 'L', 1),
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
      fill('M3 8.5l2-5.5h1.2l2 5.5H7.1l-.45-1.3H4.55l-.45 1.3zM4.9 6.2h1.4L5.6 4.2z', 'L'),
      fill('M11.4 4.6c1 0 1.6.5 1.6 1.5v2.4h-1v-.4c-.25.3-.6.5-1.1.5-.75 0-1.3-.45-1.3-1.1 0-.7.55-1.1 1.6-1.1h.8c0-.5-.3-.8-.8-.8-.35 0-.7.1-1 .35l-.4-.75c.45-.3 1-.45 1.6-.45zm.6 2.3h-.65c-.5 0-.7.15-.7.4s.2.45.55.45c.4 0 .7-.2.8-.5z', 'b'),
      rect(3.5, 10.5, 3, 2.5, 'g', 'L'), rect(6.5, 10.5, 3, 2.5, 'a', 'L'), rect(9.5, 10.5, 3, 2.5, 'b', 'L'),
    ],
    l: [
      rect(2.5, 3.5, 27, 25, 'P', 'L', { rx: 1.5 }),
      fill('M5 17.5l4.4-11.5h2.4l4.4 11.5h-2.3l-1-2.8H8.3l-1 2.8zM9 12.8h3l-1.5-4.4z', 'L'),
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
    s: [...page(1.5, 1.5, 9, 12, 3), lines(3.5, [6.5, 8.5], 4), group({ transform: 'translate(7.5 7.5) scale(.5)' }, ...gear16('S').map(([t, a]) => [t, { ...a, strokeWidth: 2 }] as Shape))],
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
      line('M7 3.5h2M11 3.5h2M3.5 7v2M3.5 11v2', 'L', 1),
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

export const ART_TABS_A: Record<string, IconArt> = { ...INSERT, ...PAGE_LAYOUT }

// keep tree-shaken helpers referenced until the next tabs use them
void [doc16, doc32, drum16, folderOpen16, gear16, magnifier16, magnifier32, pencil16, sheet16, sheet32, sparkle, cycle, calendar, BUTT]
