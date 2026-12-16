#!/usr/bin/env node
/**
 * Draws the installable app's icons in code (no downloads, no image tools):
 * public/icons/icon.svg plus PNGs at 32, 180 (Apple touch icon), 192 and 512 px and a
 * 512 px maskable one (full-bleed background, artwork inside the 80% safe zone). The design
 * is the app's letter mark: a white "S" on a blue rounded square.
 *
 * Usage: node scripts/pwa-icons.mjs
 */
import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { deflateSync } from 'node:zlib'

const OUT = fileURLToPath(new URL('../public/icons/', import.meta.url))
mkdirSync(OUT, { recursive: true })

const BG = [0x33, 0x70, 0xff]
const INK = [0xff, 0xff, 0xff]

/**
 * The letter mark: a white "S" drawn as one round-capped stroke, the same curve as
 * LOGO_S_PATH in src/app/bar-icons.tsx (cubic Bézier segments in a 100 × 100 box).
 */
const S_START = [66, 34]
const S_SEGMENTS = [
  [[62, 27], [54, 25], [48, 25]],
  [[39, 25], [33, 30], [33, 37]],
  [[33, 45], [41, 48], [50, 50]],
  [[59, 52], [67, 55], [67, 63]],
  [[67, 70], [60, 75], [51, 75]],
  [[44, 75], [37, 72], [34, 66]],
]
const S_WIDTH = 12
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

/** Colour of a pixel in unit coordinates (0..1), or null for transparent. */
function paint(x, y, { maskable }) {
  const inset = maskable ? 0 : 0.04
  const radius = maskable ? 0 : 0.22
  // Rounded-square background.
  const bx = Math.max(inset + radius - x, 0, x - (1 - inset - radius))
  const by = Math.max(inset + radius - y, 0, y - (1 - inset - radius))
  if (x < inset || x > 1 - inset || y < inset || y > 1 - inset || Math.hypot(bx, by) > radius) return null
  // The maskable icon keeps the letter a little smaller, well inside the 80% safe zone.
  const scale = maskable ? 0.85 : 1
  const u = (x - 0.5) / scale + 0.5
  const v = (y - 0.5) / scale + 0.5
  return distanceToS(u, v) <= S_WIDTH / 200 ? INK : BG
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

function png(size, options) {
  const raw = Buffer.alloc((size * 4 + 1) * size)
  const samples = 3
  for (let py = 0; py < size; py++) {
    raw[py * (size * 4 + 1)] = 0
    for (let px = 0; px < size; px++) {
      // 3x3 supersampling for smooth edges.
      let r = 0, g = 0, b = 0, a = 0
      for (let sy = 0; sy < samples; sy++) {
        for (let sx = 0; sx < samples; sx++) {
          const c = paint((px + (sx + 0.5) / samples) / size, (py + (sy + 0.5) / samples) / size, options)
          if (!c) continue
          r += c[0]; g += c[1]; b += c[2]; a += 255
        }
      }
      const n = samples * samples
      const covered = a / 255 || 1
      const at = py * (size * 4 + 1) + 1 + px * 4
      raw[at] = Math.round(r / covered)
      raw[at + 1] = Math.round(g / covered)
      raw[at + 2] = Math.round(b / covered)
      raw[at + 3] = Math.round(a / n)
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
const path = `M${S_START.join(' ')}C${S_SEGMENTS.map((seg) => seg.map((p) => p.join(' ')).join(' ')).join(' ')}`
const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100">
  <rect x="4" y="4" width="92" height="92" rx="22" fill="${hex(BG)}"/>
  <path d="${path}" fill="none" stroke="${hex(INK)}" stroke-width="${S_WIDTH}" stroke-linecap="round" stroke-linejoin="round"/>
</svg>
`
writeFileSync(join(OUT, 'icon.svg'), svg)
writeFileSync(join(OUT, 'icon-32.png'), png(32, { maskable: false }))
writeFileSync(join(OUT, 'apple-touch-icon-180.png'), png(180, { maskable: true }))
writeFileSync(join(OUT, 'icon-192.png'), png(192, { maskable: false }))
writeFileSync(join(OUT, 'icon-512.png'), png(512, { maskable: false }))
writeFileSync(join(OUT, 'icon-maskable-512.png'), png(512, { maskable: true }))
console.log(`Wrote icons to ${OUT}`)
