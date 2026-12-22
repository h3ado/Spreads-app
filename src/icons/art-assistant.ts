/**
 * Icon drawings for the Assistant panel (src/ai/ui): the action cards of its empty state, the
 * header's New conversation button and the small line glyphs (stop, chevron, arrows, cross, tick,
 * exclamation mark). Added to the kit by src/ai/ui/icons.ts, so they travel with the panel's lazy
 * chunk and never reach the start-up bundle.
 *
 * Same style as art.ts: filled shapes, paper fills, a crisp 1 px outline on the .5 grid, purple for
 * AI. The glyphs are drawn in line (L) only; `.ai-glyph` points --ico-line at the text colour.
 */
import { badge16, badge32, circle, clipboard16, clipboard32, line, path, rect, sheet16, sheet32, sparkle, type IconArt } from './kit'

const J = { strokeLinejoin: 'round' } as const

export const ART_ASSISTANT: Record<string, IconArt> = {
  /** Explain workbook: a sheet, a speech bubble with two text lines over its corner, a sparkle. */
  'ai-explain-workbook-icon': {
    s: [
      ...sheet16(0.5, 0.5, 11, 10),
      path('M5.5 6.5h9v6h-4.5l-2.5 2v-2h-2z', 'P', 'L', J),
      line('M7.5 8.5h5M7.5 10.5h3', 'S'),
      sparkle(13.2, 3, 2.5, 'p', 'none'),
    ],
    l: [
      ...sheet32(1.5, 2.5, 22, 20),
      path('M11.5 13.5h18v12h-9.5l-4.5 4v-4h-4z', 'P', 'L', J),
      line('M15 17.5h11M15 21.5h7', 'S', 1.6),
      sparkle(27, 6.5, 4.5, 'p'),
    ],
  },
  /** Explain selection: a sheet with a blue selected range and its fill handle, a sparkle. */
  'ai-explain-selection-icon': {
    s: [
      ...sheet16(0.5, 2.5, 13, 11),
      rect(4.5, 5.5, 5, 4, 'B', 'b', { strokeWidth: 1.4 }),
      rect(8.5, 8.5, 2.2, 2.2, 'b', 'P', { strokeWidth: 0.6 }),
      sparkle(13, 3, 2.6, 'p', 'none'),
    ],
    l: [
      ...sheet32(1.5, 5.5, 25, 22),
      rect(5.5, 15.5, 11, 6, 'B', 'b', { strokeWidth: 2 }),
      rect(14.8, 19.8, 3.6, 3.6, 'b', 'P', { strokeWidth: 1 }),
      sparkle(26.5, 6, 4.5, 'p'),
    ],
  },
  /** Fix error in cell: a cell holding a red error dot with "!", a green tick badge. */
  'ai-fix-error-icon': {
    s: [
      rect(0.5, 2.5, 12, 8, 'P'),
      circle(4.5, 6.5, 2.6, 'r', 'none'),
      line('M4.5 5.1v1.5', 'W', 1.1),
      circle(4.5, 8, 0.6, 'W', 'none'),
      line('M8.5 5.5h2', 'S'),
      ...badge16('check', 'g'),
    ],
    l: [
      rect(1.5, 5.5, 25, 16, 'P', 'L', { rx: 1 }),
      circle(9.5, 13.5, 5, 'r', 'none'),
      line('M9.5 10.6v3.2', 'W', 2),
      circle(9.5, 16.5, 1.1, 'W', 'none'),
      line('M17.5 11.5h5.5M17.5 15h3.5', 'S', 1.6),
      ...badge32('check', 'g'),
    ],
  },
  /** Build a model: a sheet with three rising blue bars, a sparkle. */
  'ai-build-model-icon': {
    s: [
      rect(0.5, 3.5, 12, 11, 'P'),
      rect(1, 4, 11, 2, 'G', 'none'),
      line('M0.5 6.5h12', 'g'),
      rect(2.5, 10, 2, 3, 'b', 'none'),
      rect(5.5, 8.5, 2, 4.5, 'b', 'none'),
      rect(8.5, 7.5, 2, 5.5, 'b', 'none'),
      sparkle(13, 3, 2.6, 'p', 'none'),
    ],
    l: [
      rect(1.5, 6.5, 24, 23, 'P'),
      rect(2, 7, 23, 3.5, 'G', 'none'),
      line('M1.5 10.5h24', 'g'),
      rect(5, 21, 4, 5, 'b', 'none'),
      rect(11.5, 17.5, 4, 8.5, 'b', 'none'),
      rect(18, 13.5, 4, 12.5, 'b', 'none'),
      line('M4 26.5h19', 'S'),
      sparkle(26.5, 6, 4.5, 'p'),
    ],
  },
  /** Run a task: a clipboard checklist, two green ticks with grey lines, a sparkle. */
  'ai-task-icon': {
    s: [
      ...clipboard16(),
      rect(4, 5, 7, 8.5, 'P', 'none'),
      line('M4.9 7.3l.9.9 1.4-1.6', 'g', 1.1, J),
      line('M8.5 7.5h1.8', 'S'),
      line('M4.9 10.8l.9.9 1.4-1.6', 'g', 1.1, J),
      line('M8.5 11h1.8', 'S'),
      sparkle(13.3, 3, 2.4, 'p', 'none'),
    ],
    l: [
      ...clipboard32(),
      rect(7.5, 9, 13, 18, 'P', 'none'),
      line('M9.5 14l2 2 3-3.5', 'g', 1.8, J),
      line('M16.5 14.5h2.5', 'S', 1.6),
      line('M9.5 21l2 2 3-3.5', 'g', 1.8, J),
      line('M16.5 21.5h2.5', 'S', 1.6),
      sparkle(26.5, 6.5, 4.5, 'p'),
    ],
  },
  /** Formula from a description: "fx" in blue on a paper card, a sparkle. */
  'ai-formula-icon': {
    s: [
      rect(0.5, 4.5, 12, 9, 'P', 'L', { rx: 1 }),
      line('M5.8 6.6c-1.3-.4-1.8.3-2 1.3l-.7 3.6', 'b', 1.2),
      line('M2.6 8.7h2.6', 'b', 1.1),
      line('M7.2 8.4l2.8 3M10 8.4l-2.8 3', 'b', 1.2),
      sparkle(13, 3.5, 2.6, 'p', 'none'),
    ],
    l: [
      rect(1.5, 8.5, 24, 18, 'P', 'L', { rx: 1.5 }),
      line('M11.5 12.5c-2.6-.7-3.6.6-4 2.7l-1.3 7.3', 'b', 2.2),
      line('M5.6 16.8h5.2', 'b', 2),
      line('M14.5 16.5l5.5 6M20 16.5l-5.5 6', 'b', 2.2),
      sparkle(26.5, 6.5, 4.5, 'p'),
    ],
  },
  /** New conversation: a speech bubble with a green plus badge. */
  'ai-new-chat-icon': {
    s: [
      path('M1.5 1.5h12v8.5H6.5l-3 2.5v-2.5h-2z', 'P', 'L', J),
      line('M4 4.5h7M4 7h4', 'S'),
      ...badge16('plus', 'g'),
    ],
  },

  // ---------------------------------------------------------------- line glyphs (text colour)
  'ai-glyph-stop': { s: [rect(4, 4, 8, 8, 'L', 'none', { rx: 1.5 })] },
  'ai-glyph-chevron': { s: [line('M4.5 6.5l3.5 3.5 3.5-3.5', 'L', 1.5, J)] },
  'ai-glyph-up': { s: [line('M8 12.5v-9M4.5 7l3.5-3.5L11.5 7', 'L', 1.5, J)] },
  'ai-glyph-down': { s: [line('M8 3.5v9M4.5 9l3.5 3.5L11.5 9', 'L', 1.5, J)] },
  'ai-glyph-close': { s: [line('M4.5 4.5l7 7M11.5 4.5l-7 7', 'L', 1.5)] },
  'ai-glyph-check': { s: [line('M3.5 8.5l3 3 6-6.5', 'L', 1.7, J)] },
  'ai-glyph-alert': { s: [line('M8 3.5v5.5', 'L', 1.8), circle(8, 12, 1.1, 'L', 'none')] },
}

/** The eight action cards' icons (each has a 32 px drawing). */
export const ASSISTANT_CARD_ICONS = [
  'ai-explain-workbook-icon', 'ai-explain-selection-icon', 'ai-explain-number-icon', 'ai-audit-model-icon',
  'ai-fix-error-icon', 'ai-build-model-icon', 'ai-task-icon', 'ai-formula-icon',
] as const
