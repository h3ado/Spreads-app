/**
 * The drawings, by icon key. Keys are Univer's own icon names (BoldIcon…: drawing one here
 * replaces Univer's), the app's ribbon icon keys (wb-styles-icon, ai-assistant-icon…), and the
 * kit's own names (file-*, home, group-*). See src/icons/README section in CLAUDE.md.
 *
 * Colour meanings: green = sheets and cells, blue = documents, save, info, red = delete, clear and
 * font colour, amber = folders, styles, highlights, purple = AI. At most three or four colours an icon.
 */
import {
  badge16, brush16, circle, clipboard16, clipboard32, doc16, docLines16, fill, folder16, folderOpen16,
  gear16, group, line, magnifier16, padlock16, padlock32, path, pencil16, person16, rect, sheet16, sheet32, sparkle,
  type IconArt, type Shape,
} from './kit'

// ------------------------------------------------------------------ glyphs

const GLYPH_A = 'M1.5 13L5 3h1.9l3.5 10H8.6l-.85-2.5H4.15L3.3 13zM4.65 9h2.6L5.95 5.1z'
const GLYPH_A_SMALL = 'M2 13l2.8-7.5h1.6L9.2 13H7.7l-.65-1.9H4.15L3.5 13zM4.6 9.8h2L5.6 6.9z'
const GLYPH_A_BAR = 'M3.6 11.2L7.1 1.5h1.8l3.5 9.7h-1.75l-.82-2.4H6.17l-.82 2.4zM6.65 7.3h2.7L8 3.3z'

/** A colour bar under a glyph, in the live colour (Univer passes it); outlined so black on dark or white on light still shows. */
const colourBar = (): Shape => rect(1.5, 12.5, 13, 2.5, 'C', 'S', { rx: 0.5 })

/** Text lines (horizontal alignment): x positions per line, a blue guide at the aligned edge. */
const alignH = (lines: Array<[number, number]>, guide: string): IconArt => ({
  s: [line(guide, 'b', 1), ...lines.map(([x, w], i) => line(`M${x} ${3.5 + i * 3}h${w}`, 'L', 1.6, { strokeLinecap: 'butt' }))],
})
/** A cell with two text lines at the top, middle or bottom, a blue guide on that side. */
const alignV = (y: number, guide: number): IconArt => ({
  s: [rect(1.5, 1.5, 13, 13, 'P'), line(`M2 ${guide}h12`, 'b', 1.2), line(`M4 ${y}h8M5.5 ${y + 2.5}h5`, 'K', 1.6, { strokeLinecap: 'butt' })],
})

/** Borders: a 2 × 2 cell square; chosen edges solid, the rest dotted. */
const EDGES = {
  t: 'M1.5 1.5h12', b: 'M1.5 13.5h12', l: 'M1.5 1.5v12', r: 'M13.5 1.5v12', h: 'M1.5 7.5h12', v: 'M7.5 1.5v12',
} as const
const border = (chosen: string, diagonals: string[] = []): IconArt => ({
  s: [
    rect(1.5, 1.5, 12, 12, 'P', 'none'),
    ...(Object.keys(EDGES) as Array<keyof typeof EDGES>).filter((e) => !chosen.includes(e)).map((e) => line(EDGES[e], 'S', 1, { strokeDasharray: '1 1', strokeLinecap: 'butt' })),
    ...diagonals.map((d) => line(d, 'b', 1.2)),
    ...(Object.keys(EDGES) as Array<keyof typeof EDGES>).filter((e) => chosen.includes(e)).map((e) => line(EDGES[e], 'K', 1, { strokeLinecap: 'square' })),
  ],
})

/** Rotated text: a word (a thick bar with a letter) along a direction, a blue arrow beside it. */
const rotated = (angle: number, arrow = true): IconArt => ({
  s: [group({ transform: `rotate(${angle} 8 8)` },
    fill('M3.5 8.8l1.7-4.6h1l1.7 4.6h-.95l-.4-1.1H4.85l-.4 1.1zM5.1 6.95h1.2l-.6-1.7z', 'L'),
    fill('M10.8 6.2c.8 0 1.35.6 1.35 1.45s-.55 1.45-1.35 1.45c-.4 0-.7-.15-.9-.4v.3h-.85V4h.85v2.6c.2-.25.5-.4.9-.4zm-.15.75c-.45 0-.75.3-.75.7s.3.7.75.7.7-.3.7-.7-.25-.7-.7-.7z', 'L'),
    ...(arrow ? [line('M3.5 11.5h8.5', 'b', 1.2), path('M14 11.5l-2.6-1.8v3.6z', 'b', 'none')] : [])),
  ],
})

/** Merge: a block of cells, inner lines dashed (merged) or solid, blue arrows. */
const merge = (inner: string, arrows: string, out = false): IconArt => ({
  s: [
    rect(1.5, 2.5, 13, 11, 'G'),
    line(inner, out ? 'L' : 'S', 1, out ? {} : { strokeDasharray: '1.5 1', strokeLinecap: 'butt' }),
    line(arrows, 'b', 1.3, { strokeLinejoin: 'round' }),
  ],
})

/** Decimal places: ".0" and ".00", a blue arrow between (left = more, right = fewer). */
const zero = (cx: number, cy: number): Shape => ['ellipse', { cx, cy, rx: 1.3, ry: 2.1, fill: 'none', stroke: 'L', strokeWidth: 1.1 }]
const dot = (cx: number, cy: number): Shape => circle(cx, cy, 0.75, 'L', 'none')
const decimals = (more: boolean): IconArt => ({
  s: [
    ...(more ? [dot(2, 6.4), zero(4.6, 4.6)] : [dot(2, 6.4), zero(4.6, 4.6), zero(8.2, 4.6)]),
    ...(more ? [dot(5.3, 14), zero(8, 12.2), zero(11.6, 12.2)] : [dot(5.3, 14), zero(8, 12.2)]),
    more ? line('M14.5 4.5h-5M11.3 2.6 9.4 4.5l1.9 1.9', 'b', 1.2, { strokeLinejoin: 'round' }) : line('M9.5 4.5h5M12.6 2.6l1.9 1.9-1.9 1.9', 'b', 1.2, { strokeLinejoin: 'round' }),
  ],
})

/** A banknote with a currency mark in the middle and two coins. */
const currency = (mark: string): IconArt => ({
  s: [
    rect(0.5, 3.5, 13, 8, 'g', 'L', { rx: 1 }),
    ['ellipse', { cx: 7, cy: 7.5, rx: 3.2, ry: 2.9, fill: 'G', stroke: 'none' }],
    line(mark, 'L', 1),
    ['ellipse', { cx: 12, cy: 13.4, rx: 3.5, ry: 1.6, fill: 'a', stroke: 'L' }],
    path('M8.5 11.8c0-.9 1.6-1.6 3.5-1.6s3.5.7 3.5 1.6v1.6', 'a', 'L'),
    ['ellipse', { cx: 12, cy: 11.8, rx: 3.5, ry: 1.6, fill: 'A', stroke: 'L' }],
  ],
})

/** Text-wrap family: lines of text in a cell whose right edge is marked. */
const wrapCell = (...shapes: Shape[]): IconArt => ({ s: [line('M12.5 1.5v13', 'S', 1, { strokeDasharray: '1.5 1', strokeLinecap: 'butt' }), ...shapes] })

// ------------------------------------------------------------------ the icons

/** Phase 1 (file bar, Home tab). The full map, with the later phases' files, is `ART` below. */
const ART_START: Record<string, IconArt> = {
  // ---------------------------------------------------------------- file bar
  'file-new': { s: [...doc16(), ...docLines16('S', [6.5, 8.5]), ...badge16('plus', 'g')] },
  'file-template': {
    s: [...doc16(), rect(5.5, 6.5, 5, 2, 'b', 'none'), rect(5.5, 9.5, 2, 3, 'G', 'none'), rect(8.5, 9.5, 2, 3, 'G', 'none'), line('M5.5 12.5h5', 'g')],
  },
  'file-open': { s: [...folderOpen16(), line('M5.5 7.5h5', 'S')] },
  'file-save': {
    s: [
      path('M2.5 1.5h9.2l2.8 2.8v10.2h-12z', 'b', 'L', { strokeLinejoin: 'round' }),
      rect(4.5, 1.5, 6, 4, 'S'),
      rect(8.5, 2.5, 1, 2, 'L', 'none'),
      rect(4.5, 8.5, 7, 6, 'P'),
      line('M6 10.5h4M6 12.5h4', 'B', 1),
    ],
  },
  'file-save-as': {
    s: [
      path('M1.5 1.5h8.2l2.8 2.8v3.7', 'none'),
      path('M1.5 1.5h8.2l2.8 2.8v4.2l-4.5 4.5v1.5h-6.5z', 'b', 'L', { strokeLinejoin: 'round' }),
      rect(3.5, 1.5, 5, 3.5, 'S'),
      rect(6.5, 2.5, 1, 1.5, 'L', 'none'),
      rect(3.5, 8.5, 6, 6, 'P'),
      line('M5 10.5h3', 'B', 1),
      ...pencil16(0, 0),
    ],
  },
  'file-share': {
    s: [...person16(10.5, 5.5, 0.85, 't'), ...person16(6, 8, 1, 'b')],
  },
  'file-open-shared': {
    s: [...folder16(), circle(11.5, 11.5, 4, 'P', 'none'), ...person16(11.5, 11.5, 0.62, 't')],
  },
  'file-history': {
    s: [
      circle(9, 7, 5.5, 'P'),
      line('M9 2.5v1M14.5 7h-1', 'S', 1),
      line('M9 4.5V7l2 1.5', 'L', 1.3, { strokeLinejoin: 'round' }),
      circle(4.5, 11.5, 3.8, 'b', 'P', { strokeWidth: 1 }),
      line('M6.4 11.5H2.8M4.4 9.9l-1.6 1.6 1.6 1.6', 'W', 1.3, { strokeLinejoin: 'round' }),
    ],
  },
  'file-print': {
    s: [
      rect(4.5, 1.5, 7, 4.5, 'P'),
      rect(1.5, 5.5, 13, 6, 'S', 'L', { rx: 1 }),
      circle(12, 7.5, 0.8, 'g', 'none'),
      rect(4.5, 9.5, 7, 5, 'P'),
      line('M6 11.5h4M6 13h2.5', 'S'),
    ],
  },
  'file-export': {
    s: [...doc16(), ...docLines16('S', [6.5, 8.5]), path('M8.5 10h3V8l3.8 3.5-3.8 3.5v-2h-3z', 'o', 'L', { strokeLinejoin: 'round' })],
  },
  'file-install': {
    s: [
      path('M1.5 9.5v5h13v-5', 'S', 'L', { strokeLinejoin: 'round' }),
      rect(4, 11.5, 8, 1, 'L', 'none'),
      path('M6 1.5h4v5h2.5L8 11 3.5 6.5H6z', 'g', 'L', { strokeLinejoin: 'round' }),
    ],
  },
  'file-settings': { s: gear16('S') },
  /** Customise: a painter's palette. */
  'file-customise': {
    s: [
      path('M8 1.5c3.6 0 6.5 2.4 6.5 5.4 0 1.9-1.4 2.8-2.9 2.8h-1.2c-.8 0-1.3.6-1.3 1.3 0 .9.8 1.2.8 2 0 .9-.8 1.5-1.9 1.5-3.6 0-6.5-2.9-6.5-6.5S4.4 1.5 8 1.5z', 'P', 'L', { strokeLinejoin: 'round' }),
      circle(4.6, 7.4, 1.3, 'r', 'none'),
      circle(6.4, 4.3, 1.3, 'a', 'none'),
      circle(10, 4.2, 1.3, 'g', 'none'),
      circle(12.3, 6.9, 1.2, 'b', 'none'),
    ],
  },
  home: {
    s: [
      path('M3.5 7.2v7.3h9V7.2L8 2.9z', 'P'),
      rect(6.5, 9.5, 3, 5, 'a'),
      path('M1 8.3L8 1.6l7 6.7', 'none', 'b', { strokeWidth: 1.8, strokeLinecap: 'round', strokeLinejoin: 'round' }),
    ],
  },

  // ---------------------------------------------------------------- Home › Clipboard
  DocPasteOptionsIcon: {
    s: [...clipboard16(), ...sheet16(6.5, 6.5, 8, 8)],
    l: [...clipboard32(), ...sheet32(12.5, 12.5, 17, 17)],
  },
  BrushIcon: { s: brush16() },
  ClearFormatDoubleIcon: {
    s: [
      fill(GLYPH_A, 'L'),
      group({ transform: 'rotate(-45 12 11)' }, rect(9, 9.25, 7, 3.5, 'P', 'L', { rx: 0.6 }), rect(9, 9.25, 3.2, 3.5, 'r', 'L', { rx: 0.6 })),
    ],
  },
  UndoIcon: { s: [line('M5 6.5h5a3.5 3.5 0 0 1 0 7H6', 'b', 2), path('M1.5 6.5L6 2.6v7.8z', 'b', 'none', { strokeLinejoin: 'round' })] },
  RedoIcon: { s: [line('M11 6.5H6a3.5 3.5 0 0 0 0 7h4', 'b', 2), path('M14.5 6.5L10 2.6v7.8z', 'b', 'none', { strokeLinejoin: 'round' })] },

  // ---------------------------------------------------------------- Home › Font
  BoldIcon: { s: [fill('M4 2.5h4.6c2.1 0 3.3 1 3.3 2.65 0 1.05-.55 1.8-1.45 2.15 1.25.3 2 1.25 2 2.55 0 1.95-1.45 3.15-3.55 3.15H4zM6.3 4.4v2.45h2c.95 0 1.45-.45 1.45-1.25S9.25 4.4 8.3 4.4zM6.3 8.75v2.85h2.2c1.05 0 1.65-.5 1.65-1.45s-.6-1.4-1.65-1.4z', 'L', { fillRule: 'evenodd' })] },
  ItalicIcon: { s: [fill('M6.5 2.5h6.2v1.7h-2.2l-2.3 7.6h2.1v1.7H4.1v-1.7h2.2l2.3-7.6H6.5z', 'L')] },
  UnderlineIcon: {
    s: [fill('M4 1.5h2.1v5.9c0 1.5.7 2.3 1.9 2.3s1.9-.8 1.9-2.3V1.5H12v6c0 2.6-1.5 4-4 4s-4-1.4-4-4z', 'L'), rect(3, 13, 10, 1.5, 'b', 'none')],
  },
  StrikethroughIcon: {
    s: [
      line('M11.2 4.3C10.6 3.1 9.4 2.5 8 2.5c-1.9 0-3.2 1-3.2 2.5 0 1 .6 1.7 1.7 2.1', 'L', 1.8),
      line('M10.6 9.4c.4.4.6.9.6 1.5 0 1.6-1.4 2.6-3.3 2.6-1.5 0-2.8-.6-3.4-1.8', 'L', 1.8),
      line('M1.5 8h13', 'r', 1.4),
    ],
  },
  FontSizeIncreaseIcon: { s: [fill(GLYPH_A, 'L'), path('M10.8 6.5l2.35-3.5 2.35 3.5z', 'b', 'none', { strokeLinejoin: 'round' })] },
  FontSizeReduceIcon: { s: [fill(GLYPH_A_SMALL, 'L'), path('M10.8 3h4.7l-2.35 3.5z', 'b', 'none', { strokeLinejoin: 'round' })] },
  FontColorDoubleIcon: { s: [fill(GLYPH_A_BAR, 'L'), colourBar()] },
  PaintBucketDoubleIcon: {
    s: [
      path('M6.6 1.8l5 5-4.6 4.6a1.2 1.2 0 0 1-1.7 0L2 8.1a1.2 1.2 0 0 1 0-1.7z', 'P', 'L', { strokeLinejoin: 'round' }),
      path('M2.3 7.2h8.7l-3.9 3.9a1.2 1.2 0 0 1-1.7 0z', 'B', 'none'),
      line('M4.3 3.2l2.3 2.3', 'L', 1.2),
      path('M13.4 7.4c.8 1.1 1.2 1.9 1.2 2.4a1.2 1.2 0 0 1-2.4 0c0-.5.4-1.3 1.2-2.4z', 'b', 'L', { strokeWidth: 0.8, strokeLinejoin: 'round' }),
      colourBar(),
    ],
  },
  NoColorDoubleIcon: { s: [rect(2.5, 2.5, 11, 11, 'P'), line('M3.5 12.5l9-9', 'r', 1.5)] },
  AllBorderIcon: border('tblrhv'),
  NoBorderIcon: border(''),
  OuterBorderDoubleIcon: border('tblr'),
  InnerBorderDoubleIcon: border('hv'),
  UpBorderDoubleIcon: border('t'),
  DownBorderDoubleIcon: border('b'),
  LeftBorderDoubleIcon: border('l'),
  RightBorderDoubleIcon: border('r'),
  HorizontalBorderDoubleIcon: border('h'),
  VerticalBorderDoubleIcon: border('v'),
  BackSlashDoubleIcon: border('', ['M1.5 1.5l12 12']),
  SlashDoubleIcon: border('', ['M1.5 13.5l12-12']),
  LeftDoubleDiagonalDoubleIcon: border('', ['M1.5 1.5l12 12', 'M1.5 7.5l6 6']),
  LeftTridiagonalDoubleIcon: border('', ['M1.5 1.5l12 12', 'M1.5 7.5l6 6', 'M7.5 1.5l6 6']),
  RightDoubleDiagonalDoubleIcon: border('', ['M1.5 13.5l12-12', 'M7.5 13.5l6-6']),

  // ---------------------------------------------------------------- Home › Alignment
  LeftJustifyingIcon: alignH([[3, 11], [3, 7], [3, 11], [3, 6]], 'M1.5 1.5v13'),
  HorizontallyIcon: alignH([[2.5, 11], [4.5, 7], [2.5, 11], [5, 6]], 'M8 1v1.5M8 14v1.5'),
  RightJustifyingIcon: alignH([[2, 11], [6, 7], [2, 11], [7, 6]], 'M14.5 1.5v13'),
  AlignTopIcon: alignV(4.5, 2.5),
  VerticalCenterIcon: alignV(6.8, 8),
  AlignBottomIcon: alignV(9.5, 13.5),
  OverflowIcon: wrapCell(line('M1.5 5.5h7', 'L', 1.6, { strokeLinecap: 'butt' }), line('M1.5 9.5h11', 'L', 1.6, { strokeLinecap: 'butt' }), line('M12.5 9.5h2.3', 'b', 1.6, { strokeLinecap: 'butt' }), path('M15.5 9.5l-2-1.6v3.2z', 'b', 'none')),
  AutowrapIcon: wrapCell(
    line('M1.5 3.5h9', 'L', 1.6, { strokeLinecap: 'butt' }),
    line('M1.5 7.5h8a2.5 2.5 0 0 1 0 5H8', 'b', 1.3),
    path('M6 12.5l2.3-1.9v3.8z', 'b', 'none'),
    line('M1.5 12.5h3', 'L', 1.6, { strokeLinecap: 'butt' }),
  ),
  TruncationIcon: wrapCell(line('M1.5 5.5h7', 'L', 1.6, { strokeLinecap: 'butt' }), line('M1.5 9.5h11', 'L', 1.6, { strokeLinecap: 'butt' }), line('M13.6 9.5h1.6', 'S', 1.6, { strokeLinecap: 'butt' })),
  NoRotationIcon: rotated(0),
  LeftRotationFortyFiveDegreesIcon: rotated(-45),
  RightRotationFortyFiveDegreesIcon: rotated(45),
  LeftRotationNinetyDegreesIcon: rotated(-90),
  RightRotationNinetyDegreesIcon: rotated(90),
  VerticalTextIcon: {
    s: [
      fill('M5 6.3l1.7-4.6h1l1.7 4.6h-.95l-.4-1.1H6.35l-.4 1.1zM6.6 4.45h1.2l-.6-1.7z', 'L'),
      fill('M7.6 8.2c.8 0 1.35.6 1.35 1.45s-.55 1.45-1.35 1.45c-.4 0-.7-.15-.9-.4v.3h-.85V6h.85v2.6c.2-.25.5-.4.9-.4zm-.15.75c-.45 0-.75.3-.75.7s.3.7.75.7.7-.3.7-.7-.25-.7-.7-.7z', 'L'),
      line('M12 2.5v9.5', 'b', 1.2),
      path('M12 14.5l-1.8-2.6h3.6z', 'b', 'none'),
    ],
  },
  ShrinkToFitIcon: {
    s: [
      rect(1.5, 3.5, 13, 9, 'P'),
      fill('M6 10.5l1.5-4.2h1l1.5 4.2h-.9l-.33-1H7.23l-.33 1zM7.5 8.75h1L8 7.2z', 'L'),
      line('M2.5 8h2.2M3.6 6.6 5 8l-1.4 1.4', 'b', 1.1, { strokeLinejoin: 'round' }),
      line('M13.5 8h-2.2M12.4 6.6 11 8l1.4 1.4', 'b', 1.1, { strokeLinejoin: 'round' }),
    ],
  },
  MergeAllIcon: merge('M8 2.5v11M1.5 8h13', 'M3 8h3.2M4.8 6.5 6.3 8l-1.5 1.5M13 8H9.8M11.2 6.5 9.7 8l1.5 1.5'),
  HorizontalMergeIcon: merge('M8 2.5v11', 'M3 8h3.2M4.8 6.5 6.3 8l-1.5 1.5M13 8H9.8M11.2 6.5 9.7 8l1.5 1.5'),
  VerticalIntegrationIcon: merge('M1.5 8h13', 'M8 3.5v2.7M6.5 4.8 8 6.3l1.5-1.5M8 12.5V9.8M6.5 11.2 8 9.7l1.5 1.5'),
  CancelMergeIcon: merge('M8 2.5v11', 'M6.5 8H3.3M4.7 6.5 3.2 8l1.5 1.5M9.5 8h3.2M11.3 6.5 12.8 8l-1.5 1.5', true),

  // ---------------------------------------------------------------- Home › Number
  DollarIcon: currency('M8.4 6.2c-.3-.45-.8-.7-1.4-.7-.75 0-1.3.4-1.3 1s.55.85 1.3 1 1.3.4 1.3 1-.55 1-1.3 1c-.65 0-1.15-.3-1.45-.75M7 4.6v5.8'),
  EuroIcon: currency('M8.6 5.9a2 2 0 1 0 0 3.2M5.2 7h2.6M5.2 8.2h2.6'),
  PercentIcon: {
    s: [circle(4.5, 4.5, 2.5, 'G'), circle(11.5, 11.5, 2.5, 'G'), line('M12.5 2.5l-9 11', 'L', 1.5)],
  },
  AddDigitsIcon: decimals(true),
  ReduceDigitsIcon: decimals(false),

  // ---------------------------------------------------------------- Home › Styles, Help (Search, Shortcuts)
  'wb-styles-icon': {
    s: [
      rect(1.5, 1.5, 13, 4, 'a'),
      rect(1.5, 7.5, 6, 3, 'A'),
      rect(8.5, 7.5, 6, 3, 'G'),
      rect(1.5, 11.5, 6, 3, 'P'),
      rect(8.5, 11.5, 6, 3, 'B'),
      line('M3.5 3.5h5', 'L', 1),
    ],
    l: [
      rect(3.5, 4.5, 25, 7, 'a', 'L', { rx: 1 }),
      line('M6.5 8h9', 'L', 1.6),
      rect(3.5, 14.5, 12, 6, 'A', 'L', { rx: 1 }),
      rect(16.5, 14.5, 12, 6, 'G', 'L', { rx: 1 }),
      rect(3.5, 22.5, 12, 6, 'P', 'L', { rx: 1 }),
      rect(16.5, 22.5, 12, 6, 'B', 'L', { rx: 1 }),
      line('M6 17.5h5M19 17.5h5M6 25.5h4M19 25.5h6', 'L', 1),
      path('M24.5 2.5l1.1 2.4 2.4 1.1-2.4 1.1-1.1 2.4-1.1-2.4L21 6l2.4-1.1z', 'P', 'L', { strokeLinejoin: 'round' }),
    ],
  },
  ProtectIcon: {
    s: [...sheet16(1.5, 1.5, 11, 10), circle(11.5, 11.5, 4.5, 'P', 'none'), ...padlock16(8, 10)],
    l: [...sheet32(2.5, 3.5, 22, 20), rect(14, 13, 16, 18, 'P', 'none', { rx: 2 }), ...padlock32(15.5, 18.5)],
  },
  'file-formats-copy-as-icon': {
    s: [
      path('M5.5 1.5h5l2 2v7h-7z', 'S', 'L', { strokeLinejoin: 'round' }),
      path('M2.5 4.5h5l2 2v8h-7z', 'P', 'L', { strokeLinejoin: 'round' }),
      rect(4, 9, 4, 3.5, 'B', 'none'),
      path('M4 12.5l1.6-2 1.2 1.2.7-.7.5 1.5z', 'b', 'none'),
      line('M4 7.5h3', 'S'),
    ],
  },
  FeatureSearchIcon: { s: magnifier16(6.5, 6.5, 4.5) },
  KeyboardIcon: {
    s: [
      rect(0.5, 3.5, 15, 9, 'S', 'L', { rx: 1.2 }),
      ...[2, 4.5, 7, 9.5, 12].map((x) => rect(x, 5, 1.6, 1.6, 'P', 'none', { rx: 0.3 })),
      ...[3, 5.5, 8, 10.5].map((x) => rect(x, 7.4, 1.6, 1.6, 'P', 'none', { rx: 0.3 })),
      rect(4.5, 9.8, 7, 1.4, 'P', 'none', { rx: 0.3 }),
      rect(13, 7.4, 1.4, 1.6, 'b', 'none', { rx: 0.3 }),
    ],
  },

  // ---------------------------------------------------------------- Home › Assistant (purple = AI)
  'ai-assistant-icon': {
    s: [
      path('M1.5 2.5h13v9H7l-3.5 3v-3h-2z', 'p', 'L', { strokeLinejoin: 'round' }),
      sparkle(8, 7, 3.4, 'W', 'none'),
    ],
    l: [
      path('M3.5 4.5h25v17h-14l-6.5 6v-6h-4.5z', 'p', 'L', { strokeLinejoin: 'round', strokeWidth: 1 }),
      sparkle(16, 13, 6.5, 'W', 'none'),
      sparkle(23, 8.5, 2.2, 'W', 'none'),
      sparkle(9.5, 17.5, 1.6, 'W', 'none'),
    ],
  },
  'ai-actions-icon': {
    s: [
      line('M2 14l7.5-7.5', 'L', 2.6),
      line('M2 14l7.5-7.5', 'S', 1),
      line('M7.9 8.1l1.6-1.6', 'a', 1.2),
      sparkle(11.5, 4.5, 3.5, 'p'),
      sparkle(14, 10.5, 1.6, 'p', 'none'),
      sparkle(5, 2.5, 1.4, 'p', 'none'),
    ],
    l: [
      line('M4 28.5l14-14', 'L', 4.4),
      line('M4 28.5l14-14', 'S', 2.2),
      line('M15.2 17.3l2.8-2.8', 'a', 2.2, { strokeLinecap: 'butt' }),
      sparkle(22, 9, 7, 'p'),
      sparkle(27.5, 20, 3, 'p'),
      sparkle(9.5, 6, 2.6, 'p'),
    ],
  },

  // ---------------------------------------------------------------- folded-group icons (32 px)
  'group-font': {
    s: [fill(GLYPH_A_BAR, 'L'), rect(1, 12.5, 14, 3, 'r', 'none', { rx: 0.6 })],
    l: [
      fill('M3 22.5L10.2 3.5h3.6l7.2 19h-3.5l-1.7-4.8H8.2l-1.7 4.8zM9.3 14.6h5.4L12 6.9z', 'L'),
      fill('M24.8 11.5c2.8 0 4.2 1.4 4.2 4v7h-2.6v-1.3c-.7 1-1.8 1.6-3.2 1.6-2 0-3.4-1.2-3.4-2.9 0-1.9 1.5-2.9 4.2-2.9h2.3c0-1.3-.7-2-2-2-.9 0-1.7.3-2.5.9l-1-1.9c1.1-.7 2.5-1.1 4-1.1zm1.1 6.1h-1.8c-1.3 0-1.8.4-1.8 1.1s.6 1.2 1.5 1.2c1 0 1.8-.5 2.1-1.3z', 'b'),
      rect(2.5, 25.5, 27, 4, 'r', 'L', { rx: 1 }),
    ],
  },
  'group-alignment': {
    s: [line('M1.5 1.5v13', 'b'), line('M3 3.5h11M3 6.5h7M3 9.5h11M3 12.5h6', 'L', 1.6, { strokeLinecap: 'butt' })],
    l: [
      rect(3.5, 3.5, 25, 25, 'P', 'L', { rx: 1 }),
      line('M6.5 6v20', 'b', 2),
      line('M9 8.5h16M9 13.5h11M9 18.5h16M9 23.5h9', 'L', 2.4, { strokeLinecap: 'butt' }),
    ],
  },
  'group-number': {
    s: [...sheet16(), fill('M6.8 7h1.2l-.3 1.5h1.2L9.2 7h1.2l-.3 1.5h1v1.1H9.9l-.2 1h1v1.1H9.5l-.3 1.3H8l.3-1.3H7.1l-.3 1.3H5.6l.3-1.3h-1v-1.1h1.2l.2-1h-1V8.5h1.2zm.5 2.6l-.2 1h1.2l.2-1z', 'b')],
    l: [
      ...sheet32(3.5, 3.5, 25, 25),
      rect(8, 8, 20, 20, 'P', 'none'),
      fill('M14.4 12.5h2.2l-.5 2.8h2.4l.5-2.8h2.2l-.5 2.8h2v2.1h-2.4l-.4 2.2h2v2.1h-2.4l-.5 2.8h-2.2l.5-2.8h-2.4l-.5 2.8h-2.2l.5-2.8h-1.9v-2.1h2.3l.4-2.2h-1.9v-2.1h2.3zm1.3 4.9l-.4 2.2h2.4l.4-2.2z', 'b'),
    ],
  },
}

/**
 * Every drawing the kit has so far: the file bar and Home tab (what the first screen shows) at
 * start-up, then the other tabs' files, art-tabs-a.ts (Insert, Page Layout, Formulas, Data) and
 * art-tabs-b.ts (View, Finance, Review, Developer, Help, app icons, context menus), added by
 * `addArt` once index.ts `loadAllArt` has fetched them (a lazy chunk right after start-up, to keep
 * the start-up JS within its budget). Until then those keys fall back to Univer's own icons.
 */
export const ART: Record<string, IconArt> = {}
addArt(ART_START)

/** Adds drawings: later sets win for a key drawn twice, unless only the earlier one has a 32 px drawing. */
export function addArt(...sets: Array<Record<string, IconArt>>): void {
  for (const set of sets) {
    for (const [key, art] of Object.entries(set)) {
      const before = ART[key]
      ART[key] = before && before.l && !art.l ? { ...art, l: before.l } : art
    }
  }
}
