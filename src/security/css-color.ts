/**
 * Colours from workbook data (cell styles, borders, conditional formats, shapes,
 * header/footer codes) are untrusted text: a file, backup or collaborator can
 * put anything there. Wherever one reaches HTML, CSS or SVG it goes through
 * `safeCssColor`, which accepts only plain colour syntax:
 *
 *   #rgb, #rgba, #rrggbb, #rrggbbaa,
 *   rgb(r, g, b) / rgba(r, g, b, a) with numbers (or percentages) only,
 *   a CSS named colour from the fixed list below, or `transparent`.
 *
 * Anything else (quotes, semicolons, `url(…)`, `var(…)`, `expression`, markup)
 * gives the fallback. The result is safe inside a quoted attribute and a CSS
 * declaration value.
 */

const NAMED = new Set([
  'aliceblue', 'antiquewhite', 'aqua', 'aquamarine', 'azure', 'beige', 'bisque', 'black', 'blanchedalmond', 'blue',
  'blueviolet', 'brown', 'burlywood', 'cadetblue', 'chartreuse', 'chocolate', 'coral', 'cornflowerblue', 'cornsilk',
  'crimson', 'cyan', 'darkblue', 'darkcyan', 'darkgoldenrod', 'darkgray', 'darkgreen', 'darkgrey', 'darkkhaki',
  'darkmagenta', 'darkolivegreen', 'darkorange', 'darkorchid', 'darkred', 'darksalmon', 'darkseagreen', 'darkslateblue',
  'darkslategray', 'darkslategrey', 'darkturquoise', 'darkviolet', 'deeppink', 'deepskyblue', 'dimgray', 'dimgrey',
  'dodgerblue', 'firebrick', 'floralwhite', 'forestgreen', 'fuchsia', 'gainsboro', 'ghostwhite', 'gold', 'goldenrod',
  'gray', 'green', 'greenyellow', 'grey', 'honeydew', 'hotpink', 'indianred', 'indigo', 'ivory', 'khaki', 'lavender',
  'lavenderblush', 'lawngreen', 'lemonchiffon', 'lightblue', 'lightcoral', 'lightcyan', 'lightgoldenrodyellow',
  'lightgray', 'lightgreen', 'lightgrey', 'lightpink', 'lightsalmon', 'lightseagreen', 'lightskyblue', 'lightslategray',
  'lightslategrey', 'lightsteelblue', 'lightyellow', 'lime', 'limegreen', 'linen', 'magenta', 'maroon',
  'mediumaquamarine', 'mediumblue', 'mediumorchid', 'mediumpurple', 'mediumseagreen', 'mediumslateblue',
  'mediumspringgreen', 'mediumturquoise', 'mediumvioletred', 'midnightblue', 'mintcream', 'mistyrose', 'moccasin',
  'navajowhite', 'navy', 'oldlace', 'olive', 'olivedrab', 'orange', 'orangered', 'orchid', 'palegoldenrod', 'palegreen',
  'paleturquoise', 'palevioletred', 'papayawhip', 'peachpuff', 'peru', 'pink', 'plum', 'powderblue', 'purple',
  'rebeccapurple', 'red', 'rosybrown', 'royalblue', 'saddlebrown', 'salmon', 'sandybrown', 'seagreen', 'seashell',
  'sienna', 'silver', 'skyblue', 'slateblue', 'slategray', 'slategrey', 'snow', 'springgreen', 'steelblue', 'tan', 'teal',
  'thistle', 'tomato', 'turquoise', 'violet', 'wheat', 'white', 'whitesmoke', 'yellow', 'yellowgreen', 'transparent',
])

const HEX = /^#(?:[0-9a-f]{3}|[0-9a-f]{4}|[0-9a-f]{6}|[0-9a-f]{8})$/i
const NUM = String.raw`\s*[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?%?\s*`
const RGB = new RegExp(String.raw`^rgba?\((?:${NUM},${NUM},${NUM}(?:,${NUM})?|${NUM}\s${NUM}\s${NUM}(?:/${NUM})?)\)$`, 'i')

/** Whether a value is plain colour syntax (see above). */
export function isSafeCssColor(value: unknown): value is string {
  if (typeof value !== 'string') return false
  const text = value.trim()
  if (!text || text.length > 64) return false
  return HEX.test(text) || RGB.test(text) || NAMED.has(text.toLowerCase())
}

/** The colour, trimmed, when it is plain colour syntax; otherwise the fallback. */
export function safeCssColor(value: unknown, fallback: string): string
export function safeCssColor(value: unknown, fallback?: null): string | null
export function safeCssColor(value: unknown, fallback: string | null = null): string | null {
  return isSafeCssColor(value) ? value.trim() : fallback
}

/**
 * A copy of Univer style data (`IStyleData`) whose colours are all plain colour
 * syntax: `cl`, `bg` and border colours that are not are dropped. Other
 * properties are kept as they are. Used when a native file is read and when a
 * collaborator's style change is applied.
 */
export function sanitizeStyleColors<T>(style: T): T {
  if (!style || typeof style !== 'object') return style
  const s = style as Record<string, unknown>
  let out: Record<string, unknown> | null = null
  const fix = (key: string, holder: Record<string, unknown>, set: (next: Record<string, unknown>) => void) => {
    const color = holder[key] as { rgb?: unknown } | null | undefined
    if (!color || typeof color !== 'object' || !('rgb' in color) || color.rgb === undefined || color.rgb === null || isSafeCssColor(color.rgb)) return
    const { rgb: _bad, ...rest } = color
    void _bad
    set({ ...holder, [key]: rest })
  }
  for (const key of ['cl', 'bg']) fix(key, out ?? s, (next) => (out = next))
  const bd = (out ?? s).bd as Record<string, unknown> | null | undefined
  if (bd && typeof bd === 'object') {
    let borders: Record<string, unknown> | null = null
    for (const side of Object.keys(bd)) {
      const line = (borders ?? bd)[side] as Record<string, unknown> | null | undefined
      if (!line || typeof line !== 'object') continue
      fix('cl', line, (next) => (borders = { ...(borders ?? bd), [side]: next }))
    }
    if (borders) out = { ...(out ?? s), bd: borders }
  }
  return (out ?? style) as T
}

const isRecord = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)

/**
 * Fixes, in place, every style colour in a workbook snapshot: the shared
 * `styles` table and styles written inline on cells (`cellData[r][c].s` as an
 * object). Cheap: only style objects are visited. Returns the same object.
 */
export function sanitizeWorkbookStyles<T>(workbook: T): T {
  if (!isRecord(workbook)) return workbook
  const styles = workbook.styles
  if (isRecord(styles)) for (const key of Object.keys(styles)) styles[key] = sanitizeStyleColors(styles[key])
  const sheets = workbook.sheets
  if (isRecord(sheets)) {
    for (const sheet of Object.values(sheets)) {
      const cells = isRecord(sheet) ? sheet.cellData : null
      if (!isRecord(cells)) continue
      for (const row of Object.values(cells)) {
        if (!isRecord(row)) continue
        for (const cell of Object.values(row)) {
          if (isRecord(cell) && isRecord(cell.s)) cell.s = sanitizeStyleColors(cell.s)
        }
      }
    }
  }
  return workbook
}

/**
 * Fixes, in place, style colours anywhere in a collaborator's mutation
 * parameters (cell values with inline styles, style changes, border changes).
 * Mutations are small; the walk stops at a modest depth.
 */
export function sanitizeColorsDeep<T>(value: T, depth = 10): T {
  if (depth <= 0 || !value || typeof value !== 'object') return value
  if (Array.isArray(value)) {
    for (let i = 0; i < value.length; i++) value[i] = sanitizeColorsDeep(value[i], depth - 1)
    return value
  }
  const fixed = sanitizeStyleColors(value as Record<string, unknown>)
  for (const key of Object.keys(fixed)) fixed[key] = sanitizeColorsDeep(fixed[key], depth - 1)
  return fixed as T
}
