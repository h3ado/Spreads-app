/**
 * Icon drawings for the buttons Excel's ribbon has that pass 2 added (src/xl): indent, the tick
 * boxes, the nine chart families, Recommended PivotTables, Forms, SmartArt, Screenshot, WordArt,
 * Object, Equation, Symbol, theme Colors and Fonts, Recently Used and More Functions, connection
 * Properties, Currencies, Proofing, the comment buttons, Always Open Read-Only, Hide Ink, Page
 * Layout view, Zoom to Selection and the Window buttons. Original artwork in the kit's style (see
 * art.ts); in the same lazy chunk as the other tabs' drawings.
 *
 * Large buttons take the 16 px drawing at twice the size with its outlines kept one pixel wide
 * (`large`), unless a 32 px drawing is given.
 */
import { ART_TABS_A, badge, fx, tip } from './art-tabs-a'
import { circle, doc16, docLines16, fill, group, line, magnifier16, padlock16, path, rect, sheet16, sheet32, type IconArt, type Paint, type Shape } from './kit'

const R = { strokeLinejoin: 'round' } as const

/** A 16 px drawing at 32 px: positions doubled onto the half-pixel grid, hairlines kept 1 px, thicker strokes 1.7 times as wide. */
function large(shapes: Shape[]): Shape[] {
  const grow = (shape: Shape): Shape => {
    const [tag, attrs, children] = shape
    const next: Record<string, string | number> = { ...attrs }
    if (tag !== 'g') {
      const width = typeof attrs.strokeWidth === 'number' ? attrs.strokeWidth : 1
      next.strokeWidth = width <= 1 ? 1 : Math.round(width * 1.7 * 10) / 10
      next.vectorEffect = 'non-scaling-stroke'
    }
    return children ? [tag, next, children.map(grow)] : [tag, next]
  }
  return [group({ transform: 'translate(-.5 -.5) scale(2)' }, ...shapes.map(grow))]
}
const both = (s: Shape[]): IconArt => ({ s, l: large(s) })

// ------------------------------------------------------------------ building blocks

/** A speech bubble (comment). */
const bubble = (paint: Paint = 'A'): Shape => path('M1.5 2.5h13v8H8l-3 3v-3H1.5z', paint, 'L', R)
/** A window: frame and title bar. */
const win = (x: number, y: number, w: number, h: number, bar: Paint = 'b'): Shape[] => [rect(x, y, w, h, 'P'), rect(x, y, w, 2.5, bar)]
const base = (): Shape => line('M1 13.5h14')
const axes = (): Shape => line('M1.5 2v11.5H15', 'S')

const TICKS: Record<string, IconArt> = {
  /** A ticked box, as Excel for Mac draws its ribbon tick boxes. */
  'xl-tick-on-icon': { s: [rect(2.5, 2.5, 11, 11, 'b', 'b', { rx: 2.5 }), line('M5 8.3l2.1 2.2 4-4.8', 'W', 1.7, R)] },
  'xl-tick-off-icon': { s: [rect(2.5, 2.5, 11, 11, 'P', 'S', { rx: 2.5 })] },
}

const HOME: Record<string, IconArt> = {
  /** Increase Indent: text lines, the middle ones pushed right by an arrow. */
  'xl-indent-increase-icon': { s: [line('M1.5 2.5h13M8.5 6h6M8.5 9.5h6M1.5 13h13', 'L', 1.2), line('M1.5 7.75h3', 'b', 1.5), tip(6.6, 7.75, 0, 2.6)] },
  'xl-indent-decrease-icon': { s: [line('M1.5 2.5h13M8.5 6h6M8.5 9.5h6M1.5 13h13', 'L', 1.2), line('M3.6 7.75h3', 'b', 1.5), tip(1.5, 7.75, 180, 2.6)] },
}

const CHARTS: Record<string, IconArt> = {
  'xl-chart-column-icon': { s: [rect(2.5, 8.5, 3, 5, 'b'), rect(6.5, 3.5, 3, 10, 'g'), rect(10.5, 6.5, 3, 7, 'a'), base()] },
  /** Hierarchy: a treemap. */
  'xl-chart-hierarchy-icon': { s: [rect(1.5, 2.5, 7, 11, 'b'), rect(8.5, 2.5, 6, 6, 'g'), rect(8.5, 8.5, 3, 5, 'a'), rect(11.5, 8.5, 3, 5, 'o')] },
  /** Waterfall: steps up, a step down, and the total. */
  'xl-chart-waterfall-icon': { s: [rect(1.5, 9.5, 2.5, 4, 'b'), rect(4.5, 6.5, 2.5, 3, 'g'), rect(7.5, 3.5, 2.5, 3, 'g'), rect(10.5, 3.5, 2.5, 4, 'r'), line('M4 9.5h.5M7 6.5h.5M10 3.5h.5', 'S'), base()] },
  'xl-chart-line-icon': { s: [axes(), line('M3.5 10.5l3-4 3 2.5 4-5.5', 'b', 1.6, R), line('M3.5 12l3-1.5 3 .5 4-3', 'a', 1.6, R)] },
  /** Statistical: a histogram. */
  'xl-chart-statistical-icon': { s: [rect(1.5, 9.5, 3, 4, 'b'), rect(4.5, 5.5, 3, 8, 'b'), rect(7.5, 2.5, 3, 11, 'b'), rect(10.5, 7.5, 3, 6, 'b'), base()] },
  'xl-chart-combo-icon': { s: [rect(2.5, 8.5, 3, 5, 'b'), rect(6.5, 6.5, 3, 7, 'b'), rect(10.5, 9.5, 3, 4, 'b'), base(), line('M2.5 5.5l4-3 3.5 2.5 4-3', 'a', 1.6, R)] },
  'xl-chart-pie-icon': { s: [circle(8, 8, 6, 'b'), path('M8 8V2a6 6 0 0 1 6 6z', 'a', 'L', R), path('M8 8h6a6 6 0 0 1-3 5.2z', 'g', 'L', R)] },
  'xl-chart-scatter-icon': { s: [axes(), circle(4.5, 10.5, 1.3, 'b', 'none'), circle(7, 7.5, 1.3, 'b', 'none'), circle(9.5, 9, 1.3, 'a', 'none'), circle(11.5, 4.5, 1.3, 'b', 'none'), circle(13, 7, 1.3, 'a', 'none')] },
  /** Map or Radar: a globe. */
  'xl-chart-map-icon': { s: [circle(8, 8, 6, 'B'), fill('M4.2 5.2c1.2-.9 2.6-.6 3.3.4.6.9-.2 1.7-1 2.2-.9.6-.7 1.8-1.6 2-.9.1-1.8-1.3-1.9-2.6-.1-.9.4-1.5 1.2-2zM9.6 8.4c.8-.5 2-.3 2.6.5.5.8.1 2-.6 2.6-.6.5-1.4.3-1.8-.4-.5-.8-.9-2.2.2-2.7z', 'g'), circle(8, 8, 6, 'none')] },
}

const pivot = ART_TABS_A['sheet-data-pivot-icon']
const INSERT: Record<string, IconArt> = {
  /** Recommended PivotTables: the pivot table with a tick, as Recommended Charts. */
  'xl-recommended-pivots-icon': { s: [...pivot.s, ...badge(12, 4, 3.6, 'check', 'g')], l: [...(pivot.l ?? large(pivot.s)), ...badge(25, 7.5, 6.5, 'check', 'g')] },
  /** Forms: a page of questions with tick boxes. */
  'xl-forms-icon': both([...doc16(), rect(5, 6.5, 2, 2, 'G', 'g'), rect(5, 10.5, 2, 2, 'G', 'g'), line('M8.5 7.5h2.5M8.5 11.5h2.5', 'S')]),
  /** SmartArt: one box over two, joined. */
  'xl-smartart-icon': { s: [line('M8 5v3M4 10.5V8h8v2.5', 'L'), rect(5.5, 1.5, 5, 3.5, 'g'), rect(1.5, 10.5, 5, 3.5, 'b'), rect(9.5, 10.5, 5, 3.5, 'a')] },
  /** Screenshot: a dashed frame around a picture. */
  'xl-screenshot-icon': { s: [rect(1.5, 2.5, 13, 11, 'P', 'L', { strokeDasharray: '2.2 1.6' }), rect(4, 5, 8, 6, 'B', 'b'), path('M4.5 10.5l2.5-2.5 1.5 1.5 1.5-2 1.5 3z', 'g', 'none')] },
  /** WordArt: a slanted capital A with a shadow. */
  'xl-wordart-icon': both([
    group({ transform: 'skewX(-12) translate(3.2 0)' },
      path('M2.5 13.5L6.7 2.5h2.6l4.2 11h-2.6l-.8-2.4H5.9l-.8 2.4zM6.7 9h2.6L8 5.3z', 'S', 'none', { fillRule: 'evenodd', transform: 'translate(.9 .7)' }),
      path('M2.5 13.5L6.7 2.5h2.6l4.2 11h-2.6l-.8-2.4H5.9l-.8 2.4zM6.7 9h2.6L8 5.3z', 'b', 'L', { fillRule: 'evenodd', ...R })),
  ]),
  /** Object: a frame holding a picture and a chart. */
  'xl-object-icon': both([...win(1.5, 2.5, 13, 11, 'S'), circle(5.5, 9.5, 2, 'b'), rect(9, 7.5, 3.5, 4, 'a')]),
  /** Equation: pi. */
  'xl-equation-icon': both([line('M2.5 5h11M5.5 5v8M10.5 5v6c0 1.3.6 2 1.8 2', 'b', 1.8, R)]),
  /** Symbol: omega. */
  'xl-symbol-icon': both([line('M2.5 13h3.7v-1.6C4.3 10.4 3.2 8.9 3.2 7a4.8 4.8 0 0 1 9.6 0c0 1.9-1.1 3.4-3 4.4V13h3.7', 'b', 1.7, R)]),
}

const LAYOUT: Record<string, IconArt> = {
  'xl-theme-colors-icon': { s: [rect(2.5, 2.5, 5, 5, 'b'), rect(8.5, 2.5, 5, 5, 'o'), rect(2.5, 8.5, 5, 5, 'g'), rect(8.5, 8.5, 5, 5, 'a')] },
  /** Theme Fonts: a capital and a small a. */
  'xl-theme-fonts-icon': { s: [line('M1.5 13L5 3.5 8.5 13M2.9 9.5h4.2', 'L', 1.4, R), line('M10.3 9c.5-.8 3.2-1 3.2.8V13M13.5 10.8c-2.8-.1-3.3 2.2-1.4 2.2.8 0 1.4-.6 1.4-1.3', 'b', 1.3, R)] },
  /** Headings: a sheet with its column letters and row numbers picked out. */
  'xl-headings-icon': {
    s: [rect(1.5, 2.5, 13, 11, 'P'), rect(2, 3, 12, 3, 'b', 'none'), rect(2, 6, 3, 7, 'b', 'none'), line('M5 6v7.5M9.5 6v7.5M5 9.5h9.5', 'S'), rect(1.5, 2.5, 13, 11, 'none')],
    l: [...sheet32(), rect(4, 6, 24, 3.5, 'b', 'none'), rect(4, 9.5, 3.5, 17.5, 'b', 'none'), rect(3.5, 5.5, 25, 22, 'none')],
  },
}

const FORMULAS: Record<string, IconArt> = {
  /** Recently Used: fx with a clock. */
  'xl-fx-recent-icon': both([fx(1.5, 2, 1.25, 'b', 1.5), ...badge(11.5, 11.5, 3.8, 'clock', 'a')]),
  /** More Functions: fx and three dots. */
  'xl-fx-more-icon': both([fx(3, 1.5, 1.25, 'b', 1.5), circle(4, 13.2, 1.1, 'L', 'none'), circle(8, 13.2, 1.1, 'L', 'none'), circle(12, 13.2, 1.1, 'L', 'none')]),
}

const DATA: Record<string, IconArt> = {
  /** Properties: a page with a list of settings. */
  'xl-properties-icon': { s: [...doc16(), circle(5.8, 7.5, .7, 'b', 'none'), circle(5.8, 9.5, .7, 'b', 'none'), circle(5.8, 11.5, .7, 'b', 'none'), line('M7.5 7.5h3M7.5 9.5h3M7.5 11.5h2', 'S')] },
  /** Currencies: two coins. */
  'xl-currencies-icon': both([circle(10, 9.5, 4.5, 'A'), circle(6, 6.5, 4.5, 'a'), line('M6 4.3v4.4M7.3 5.3c-.9-.7-2.6-.4-2.6.5 0 1.2 2.6.5 2.6 1.7 0 .9-1.7 1.2-2.6.5', 'L', 0.9)]),
}

const REVIEW: Record<string, IconArt> = {
  /** Spelling: a letter with a tick under it. */
  'xl-spelling-icon': both([line('M3 9L6 2.5 9 9M4.2 6.5h3.6', 'L', 1.5, R), line('M10.5 3.5h3M10.5 6h3', 'S', 1.2), line('M4.5 12l2.3 2.2 5-5.2', 'g', 1.9, R)]),
  /** Thesaurus: a book. */
  'xl-thesaurus-icon': both([path('M2.5 3a1.5 1.5 0 0 1 1.5-1.5h9.5v10H4a1.5 1.5 0 0 0-1.5 1.5z', 'b', 'L', R), path('M2.5 13A1.5 1.5 0 0 1 4 11.5h9.5v3H4A1.5 1.5 0 0 1 2.5 13z', 'P', 'L', R), line('M5.5 5h5M5.5 7.5h5', 'W', 1.2)]),
  /** Workbook Statistics: a sheet and a count. */
  'xl-statistics-icon': both([...sheet16(), ...badge(11.5, 11.5, 3.8, 'info', 'b')]),
  'xl-comment-delete-icon': both([bubble(), ...badge(11.5, 11.5, 3.8, 'cross', 'r')]),
  'xl-comment-previous-icon': both([bubble(), circle(11.5, 11.5, 3.8, 'b', 'P'), line('M13.5 11.5h-4M11.2 9.7l-1.8 1.8 1.8 1.8', 'W', 1.3, R)]),
  'xl-comment-next-icon': both([bubble(), ...badge(11.5, 11.5, 3.8, 'arrow', 'b')]),
  'xl-comment-show-icon': { s: [bubble(), line('M4 5.5h8M4 8h5', 'L', 1)] },
  /** Always Open Read-Only: a page with a padlock. */
  'xl-read-only-icon': both([...doc16(), ...docLines16('S', [7.5]), ...padlock16()]),
  /** Hide Ink: a pen stroke crossed out. */
  'xl-hide-ink-icon': both([line('M2 11c2-6 3.5-6 4.5-2s2.5 4 3.5 0 2.5-3 4-1', 'p', 1.7, R), line('M2.5 14L13.5 2.5', 'r', 1.5)]),
}

/** Buttons that are large on Excel's ribbon and had only a 16 px drawing: that drawing at 32 px. */
const GROWN: Record<string, IconArt> = Object.fromEntries(['print-setup-icon', 'sheet-audit-icon-show', 'sheet-audit-icon-errors', 'linked-icon-geography', 'sheet-tools-icon-sort'].filter((key) => ART_TABS_A[key] && !ART_TABS_A[key].l).map((key) => [key, both(ART_TABS_A[key].s)]))

const VIEW: Record<string, IconArt> = {
  /** Page Layout view: a page with its margins and a ruler along the top. */
  'xl-page-layout-icon': both([rect(2.5, 1.5, 11, 13, 'P'), rect(2.5, 1.5, 11, 2.5, 'A'), line('M5 1.5v1.2M7 1.5v1.2M9 1.5v1.2M11 1.5v1.2', 'L', 0.8), rect(4.5, 6, 7, 6.5, 'G', 'g'), line('M4.5 8.2h7M4.5 10.3h7M7.5 6v6.5', 'g', 0.8)]),
  /** Zoom to Selection: a magnifying glass over selected cells. */
  'xl-zoom-selection-icon': both([...magnifier16(), rect(4.5, 4.5, 4, 4, 'G', 'g')]),
  'xl-new-window-icon': both([...win(1.5, 2.5, 13, 10), ...badge(11.5, 11.5, 3.8, 'plus', 'g')]),
  /** Arrange All: four windows side by side and one above the other. */
  'xl-arrange-all-icon': both([...win(1.5, 1.5, 6, 6), ...win(8.5, 1.5, 6, 6), ...win(1.5, 8.5, 6, 6), ...win(8.5, 8.5, 6, 6)]),
  'xl-split-icon': { s: [rect(1.5, 2.5, 13, 11, 'P'), line('M8 2.5v11M1.5 8h13', 'b', 1.5, { strokeLinecap: 'butt' })] },
  'xl-window-hide-icon': { s: [...win(1.5, 2.5, 13, 11, 'S'), line('M4 12.5l8-7', 'r', 1.5)] },
  'xl-window-unhide-icon': { s: [...win(1.5, 2.5, 13, 11), line('M5.5 9.8l1.8 1.8 3.4-3.8', 'g', 1.6, R)] },
  /** Switch Windows: one window in front of another. */
  'xl-switch-windows-icon': both([...win(1.5, 1.5, 9, 7.5, 'S'), ...win(5.5, 6.5, 9, 8)]),
}

export const ART_TABS_C: Record<string, IconArt> = { ...TICKS, ...HOME, ...CHARTS, ...INSERT, ...LAYOUT, ...FORMULAS, ...DATA, ...REVIEW, ...VIEW, ...GROWN }
