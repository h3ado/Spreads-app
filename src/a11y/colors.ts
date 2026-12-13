/**
 * WCAG 2.1 colour contrast (https://www.w3.org/TR/WCAG21/#dfn-contrast-ratio):
 * relative luminance of sRGB colours, the contrast ratio, the thresholds for
 * normal and large text, and the nearest font colour that passes.
 */

export type RGB = [number, number, number]

/** "#rgb", "#rrggbb", "rgb(r, g, b)" / "rgba(...)" (alpha ignored) -> [r, g, b] in 0..255, or null. */
export function parseColor(text: string | null | undefined | void): RGB | null {
  if (!text) return null
  const s = text.trim().toLowerCase()
  let m = /^#?([0-9a-f]{6})([0-9a-f]{2})?$/.exec(s)
  if (m) return [0, 2, 4].map((i) => parseInt(m![1].slice(i, i + 2), 16)) as RGB
  m = /^#?([0-9a-f]{3})$/.exec(s)
  if (m) return [0, 1, 2].map((i) => parseInt(m![1][i] + m![1][i], 16)) as RGB
  m = /^rgba?\(\s*(\d+(?:\.\d+)?)\s*,\s*(\d+(?:\.\d+)?)\s*,\s*(\d+(?:\.\d+)?)/.exec(s)
  if (m) return [Number(m[1]), Number(m[2]), Number(m[3])].map((v) => Math.max(0, Math.min(255, Math.round(v)))) as RGB
  if (s === 'black') return [0, 0, 0]
  if (s === 'white') return [255, 255, 255]
  return null
}

export function toHex([r, g, b]: RGB): string {
  return `#${[r, g, b].map((v) => Math.round(v).toString(16).padStart(2, '0')).join('')}`
}

function channel(value: number): number {
  const c = value / 255
  return c <= 0.04045 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4
}

/** WCAG relative luminance, 0 (black) to 1 (white). */
export function luminance([r, g, b]: RGB): number {
  return 0.2126 * channel(r) + 0.7152 * channel(g) + 0.0722 * channel(b)
}

/** WCAG contrast ratio, 1 to 21. */
export function contrastRatio(a: RGB, b: RGB): number {
  const la = luminance(a)
  const lb = luminance(b)
  return (Math.max(la, lb) + 0.05) / (Math.min(la, lb) + 0.05)
}

/** Large text (WCAG): at least 18 pt, or at least 14 pt and bold. */
export function isLargeText(sizePt: number, bold: boolean): boolean {
  return sizePt >= 18 || (bold && sizePt >= 14)
}

/** The ratio text of that size needs (WCAG 2.1 AA): 3:1 for large text, 4.5:1 otherwise. */
export function requiredRatio(sizePt: number, bold: boolean): number {
  return isLargeText(sizePt, bold) ? 3 : 4.5
}

/** Rounded down to two decimals, so a reported "4.49" never reads as passing. */
export function formatRatio(ratio: number): string {
  return `${(Math.floor(ratio * 100) / 100).toFixed(2)}:1`
}

const mix = (a: RGB, b: RGB, t: number): RGB => [0, 1, 2].map((i) => Math.round(a[i] + (b[i] - a[i]) * t)) as RGB

/**
 * The font colour closest to `fg` that reaches `needed` against `bg`: `fg` moved
 * towards black or towards white (whichever needs the smaller step), keeping its hue.
 * Null when neither direction can reach the ratio (cannot happen for needed <= 4.5
 * on any background, since black or white always gives at least 4.58:1).
 */
export function suggestColor(fg: RGB, bg: RGB, needed: number): RGB | null {
  if (contrastRatio(fg, bg) >= needed) return fg
  let best: { color: RGB; t: number } | null = null
  for (const target of [[0, 0, 0], [255, 255, 255]] as RGB[]) {
    if (contrastRatio(target, bg) < needed) continue
    let lo = 0
    let hi = 1
    for (let i = 0; i < 24; i++) {
      const mid = (lo + hi) / 2
      if (contrastRatio(mix(fg, target, mid), bg) >= needed) hi = mid
      else lo = mid
    }
    // Rounding to whole channel values can land a hair short: step on until it passes.
    let t = hi
    let color = mix(fg, target, t)
    while (contrastRatio(color, bg) < needed && t < 1) {
      t = Math.min(1, t + 0.005)
      color = mix(fg, target, t)
    }
    if (!best || t < best.t) best = { color, t }
  }
  return best?.color ?? null
}
