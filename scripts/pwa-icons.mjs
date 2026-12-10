#!/usr/bin/env node
/**
 * Draws the installable app's icons in code (no downloads, no image tools):
 * public/icons/icon.svg plus PNGs at 192 and 512 px and a 512 px maskable
 * one (full-bleed background, artwork inside the 80% safe zone).
 *
 * Usage: node scripts/pwa-icons.mjs
 */
import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { deflateSync } from 'node:zlib'

const OUT = fileURLToPath(new URL('../public/icons/', import.meta.url))
mkdirSync(OUT, { recursive: true })

const BG = [0x1f, 0x6f, 0xeb]
const SHEET = [0xff, 0xff, 0xff]
const HEADER = [0xd6, 0xe4, 0xfb]
const LINE = [0x9d, 0xb7, 0xe8]
const ACCENT = [0x2d, 0xa4, 0x4e]

/** Colour of a pixel in unit coordinates (0..1), or null for transparent. */
function paint(x, y, { maskable }) {
  const inset = maskable ? 0 : 0.04
  const radius = maskable ? 0 : 0.2
  // Rounded-square background.
  const bx = Math.max(inset + radius - x, 0, x - (1 - inset - radius))
  const by = Math.max(inset + radius - y, 0, y - (1 - inset - radius))
  if (x < inset || x > 1 - inset || y < inset || y > 1 - inset || Math.hypot(bx, by) > radius) return null
  // The sheet, smaller on the maskable icon so it stays in the safe zone.
  const s0 = maskable ? 0.27 : 0.2
  const s1 = 1 - s0
  if (x < s0 || x > s1 || y < s0 || y > s1) return BG
  const u = (x - s0) / (s1 - s0)
  const v = (y - s0) / (s1 - s0)
  const line = 0.018
  const columns = [0.3, 0.65]
  const rows = [0.22, 0.48, 0.74]
  if (columns.some((c) => Math.abs(u - c) < line) || rows.some((r) => Math.abs(v - r) < line)) return LINE
  if (v < 0.22) return HEADER
  // A small bar chart in the last column.
  if (u > 0.65 && v > 0.48) {
    const bars = [[0.7, 0.8, 0.74], [0.82, 0.92, 0.58]]
    if (bars.some(([a, b, top]) => u > a && u < b && v > top && v < 0.96)) return ACCENT
  }
  return SHEET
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
const svg = `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100">
  <rect x="4" y="4" width="92" height="92" rx="20" fill="${hex(BG)}"/>
  <rect x="20" y="20" width="60" height="60" fill="${hex(SHEET)}"/>
  <rect x="20" y="20" width="60" height="13.2" fill="${hex(HEADER)}"/>
  <g stroke="${hex(LINE)}" stroke-width="2.2"><path d="M38 20v60M59 20v60M20 33.2h60M20 48.8h60M20 64.4h60"/></g>
  <g fill="${hex(ACCENT)}"><rect x="62" y="64.4" width="6" height="13"/><rect x="69.2" y="54.8" width="6" height="22.6"/></g>
</svg>
`
writeFileSync(join(OUT, 'icon.svg'), svg)
writeFileSync(join(OUT, 'icon-192.png'), png(192, { maskable: false }))
writeFileSync(join(OUT, 'icon-512.png'), png(512, { maskable: false }))
writeFileSync(join(OUT, 'icon-maskable-512.png'), png(512, { maskable: true }))
console.log(`Wrote icons to ${OUT}`)
