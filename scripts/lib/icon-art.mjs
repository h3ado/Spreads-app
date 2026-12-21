// The Spreads mark, drawn in code (no image tools, no downloads): a white "S" (one round-capped
// stroke, the same curve as LOGO_S_PATH in src/app/bar-icons.tsx) in white on a near-black rounded square with a green cell grid, (formerly the
// app's accent blue), with a faint 4 × 4 cell grid behind the letter at sizes where it stays crisp
// (48 px and up). At 16 and 32 px only the square and a slightly heavier "S" are drawn, so the
// letter stays legible in a tab or the menu bar.
//
// Variants: `web` (4% inset, PWA and favicon PNGs), `maskable` (full bleed, letter inside the 80%
// safe zone) and `mac` (the macOS app icon grid: an 824/1024 body with a soft shadow).
import { deflateSync } from 'node:zlib'

/** The mark's background: near-black (2026-12-21: black with a green S, the user's choice). */
export const ACCENT = [0x14, 0x16, 0x1a]
const ACCENT_DEEP = [0x05, 0x06, 0x08]
/** The letter: white. */
const INK = [0xff, 0xff, 0xff]
/** The cell grid behind it: green. */
const GRID = [0x2f, 0xb3, 0x6b]

export const S_START = [66, 34]
export const S_SEGMENTS = [
  [[62, 27], [54, 25], [48, 25]],
  [[39, 25], [33, 30], [33, 37]],
  [[33, 45], [41, 48], [50, 50]],
  [[59, 52], [67, 55], [67, 63]],
  [[67, 70], [60, 75], [51, 75]],
  [[44, 75], [37, 72], [34, 66]],
]
export const S_PATH = `M${S_START.join(' ')}C${S_SEGMENTS.map((seg) => seg.map((p) => p.join(' ')).join(' ')).join(' ')}`
/** Stroke width in the 100-unit box; heavier when the icon is tiny. */
export const sWidth = (/** @type {number} */ size) => (size <= 32 ? 14 : 12)
/** Grid lines (4 × 4 cells) in the 100-unit box, and whether a size draws them. */
export const GRID_LINES = [27, 50, 73]
export const gridAt = (/** @type {number} */ size) => size >= 48

const S_POINTS = (() => {
  const points = [S_START]
  let from = S_START
  for (const [c1, c2, to] of S_SEGMENTS) {
    for (let i = 1; i <= 40; i++) {
      const t = i / 40
      const u = 1 - t
      points.push([0, 1].map((k) => u * u * u * from[k] + 3 * u * u * t * c1[k] + 3 * u * t * t * c2[k] + t * t * t * to[k]))
    }
    from = to
  }
  return points.map(([x, y]) => [x / 100, y / 100])
})()

function distanceToS(x, y) {
  let best = Infinity
  for (let i = 1; i < S_POINTS.length; i++) {
    const [ax, ay] = S_POINTS[i - 1]
    const [bx, by] = S_POINTS[i]
    const dx = bx - ax
    const dy = by - ay
    const t = Math.max(0, Math.min(1, ((x - ax) * dx + (y - ay) * dy) / (dx * dx + dy * dy || 1)))
    best = Math.min(best, Math.hypot(x - ax - t * dx, y - ay - t * dy))
  }
  return best
}

const GEOMETRY = {
  web: { inset: 0.04, radius: 0.22, letter: 1 },
  maskable: { inset: 0, radius: 0, letter: 0.85 },
  // macOS: 824 × 824 body centred on 1024 (inset 100), corner radius ≈ 185.
  mac: { inset: 100 / 1024, radius: 185 / 1024, letter: 1 / 0.92 },
}

/** Signed distance from (x, y) to the rounded square (negative inside). */
function boxDistance(x, y, inset, radius) {
  const half = 0.5 - inset
  const qx = Math.abs(x - 0.5) - (half - radius)
  const qy = Math.abs(y - 0.5) - (half - radius)
  return Math.hypot(Math.max(qx, 0), Math.max(qy, 0)) + Math.min(Math.max(qx, qy), 0) - radius
}

const mix = (a, b, t) => a.map((v, i) => v + (b[i] - v) * t)

/**
 * RGBA (0–255) of a point in unit coordinates.
 * @param {number} x @param {number} y @param {{ variant: 'web' | 'maskable' | 'mac', size: number }} o
 */
function paint(x, y, o) {
  const g = GEOMETRY[o.variant]
  const d = boxDistance(x, y, g.inset, g.radius)
  if (d > 0) {
    if (o.variant !== 'mac') return [0, 0, 0, 0]
    // A soft shadow under the body (macOS icons sit on a shadow).
    const sd = boxDistance(x, y - 0.012, g.inset, g.radius)
    const alpha = Math.max(0, 1 - sd / 0.03) ** 2 * 0.32
    return [0, 0, 0, alpha * 255]
  }
  // Letter coordinates: the 100-unit art box scaled into the body.
  const body = 1 - 2 * g.inset
  const scale = g.variant === 'web' ? 1 : body * g.letter
  const u = (x - 0.5) / (g.variant === 'web' ? 1 : scale) + 0.5
  const v = (y - 0.5) / (g.variant === 'web' ? 1 : scale) + 0.5
  // The letter lies within 0.25–0.75 (plus half a stroke): skip the distance test elsewhere.
  if (u > 0.18 && u < 0.82 && v > 0.13 && v < 0.87 && distanceToS(u, v) <= sWidth(o.size) / 200) return [...INK, 255]
  // Background: the accent, a little deeper towards the bottom on the Mac icon.
  let bg = o.variant === 'mac' ? mix(ACCENT, ACCENT_DEEP, Math.max(0, Math.min(1, (y - g.inset) / body))) : ACCENT
  if (gridAt(o.size)) {
    const line = 0.8 / 100
    const onGrid = GRID_LINES.some((p) => Math.abs(u - p / 100) <= line || Math.abs(v - p / 100) <= line) && u > 0.04 && u < 0.96 && v > 0.04 && v < 0.96
    if (onGrid) bg = mix(bg, GRID, 0.55)
  }
  return [...bg, 255]
}

function crc32(bytes) {
  let crc = ~0
  for (const byte of bytes) {
    crc ^= byte
    for (let k = 0; k < 8; k++) crc = (crc >>> 1) ^ (0xedb88320 & -(crc & 1))
  }
  return ~crc >>> 0
}

function chunk(type, data) {
  const out = Buffer.alloc(12 + data.length)
  out.writeUInt32BE(data.length, 0)
  out.write(type, 4, 'ascii')
  data.copy(out, 8)
  out.writeUInt32BE(crc32(out.subarray(4, 8 + data.length)), 8 + data.length)
  return out
}

/**
 * A PNG of the mark (RGBA, 3 × 3 supersampled).
 * @param {number} size @param {'web' | 'maskable' | 'mac'} variant
 */
export function png(size, variant) {
  const raw = Buffer.alloc((size * 4 + 1) * size)
  const samples = 3
  for (let py = 0; py < size; py++) {
    raw[py * (size * 4 + 1)] = 0
    for (let px = 0; px < size; px++) {
      let r = 0, g = 0, b = 0, a = 0
      for (let sy = 0; sy < samples; sy++) {
        for (let sx = 0; sx < samples; sx++) {
          const c = paint((px + (sx + 0.5) / samples) / size, (py + (sy + 0.5) / samples) / size, { variant, size })
          r += c[0] * c[3]; g += c[1] * c[3]; b += c[2] * c[3]; a += c[3]
        }
      }
      const at = py * (size * 4 + 1) + 1 + px * 4
      raw[at] = a ? Math.round(r / a) : 0
      raw[at + 1] = a ? Math.round(g / a) : 0
      raw[at + 2] = a ? Math.round(b / a) : 0
      raw[at + 3] = Math.round(a / (samples * samples))
    }
  }
  const header = Buffer.alloc(13)
  header.writeUInt32BE(size, 0)
  header.writeUInt32BE(size, 4)
  header[8] = 8 // bit depth
  header[9] = 6 // RGBA
  return Buffer.concat([Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]), chunk('IHDR', header), chunk('IDAT', deflateSync(raw, { level: 9 })), chunk('IEND', Buffer.alloc(0))])
}

const hex = (c) => `#${c.map((n) => n.toString(16).padStart(2, '0')).join('')}`

/** The favicon / scalable icon (grid drawn faintly; browsers scale it to every size). */
export function svg() {
  const grid = GRID_LINES.map((p) => `M${p} 8V92M8 ${p}H92`).join('')
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100">
  <rect x="4" y="4" width="92" height="92" rx="22" fill="${hex(ACCENT)}"/>
  <path d="${grid}" stroke="${hex(GRID)}" stroke-opacity="0.55" stroke-width="1.6"/>
  <path d="${S_PATH}" fill="none" stroke="${hex(INK)}" stroke-width="13" stroke-linecap="round" stroke-linejoin="round"/>
</svg>
`
}
