#!/usr/bin/env node
/**
 * Dark mode for the feature panels' style sheets without hand-editing every
 * colour: each hard-coded colour in src/** /*.css becomes
 * `var(--dk-<role>-<hex>, <original>)`, and src/app/dark-palette.css defines
 * those variables only under `:root[data-theme='dark']`. Light mode is
 * unchanged (the fallback is the original colour).
 *
 * The dark colour depends on how the colour is used: text colours that are
 * dark become light, light surfaces and borders become dark, saturated accents
 * keep their hue (text accents get lighter), and dark surfaces (tooltips) and
 * white text on accents stay as they are.
 *
 * Idempotent: run again after adding CSS (`node scripts/dark-palette.mjs`).
 * Skips src/app/app.css and src/workbook (they use the --sa-* variables).
 *
 * The two theme variants (src/app/theme.ts) get their own blocks: Blackout
 * (data-variant='blackout', also dark) makes the dark surfaces darker still,
 * and Paper (data-variant='paper', a light scheme) tints near-white neutral
 * surfaces the colour of paper.
 */
import { readdirSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { join, relative } from 'node:path'
import { fileURLToPath } from 'node:url'

const ROOT = fileURLToPath(new URL('..', import.meta.url))
const SRC = join(ROOT, 'src')
const OUT = join(SRC, 'app', 'dark-palette.css')
// Charts draw their own light/dark theme; the app shell and workbook dialogs use --sa-* variables;
// the icon kit (src/icons/icons.css) has its own theme blocks.
const SKIP = [join(SRC, 'app'), join(SRC, 'workbook'), join(SRC, 'charts', 'render'), join(SRC, 'icons')]
const KEEP_SELECTORS = /pr-paper|pr-thumb__paper|pr-page\b|pr-hfpreview/

function files(dir) {
  return readdirSync(dir).flatMap((name) => {
    const full = join(dir, name)
    if (SKIP.some((skip) => full.startsWith(skip))) return []
    return statSync(full).isDirectory() ? files(full) : full.endsWith('.css') ? [full] : []
  })
}

const toRgb = (hex) => {
  let h = hex.replace('#', '')
  if (h.length === 3) h = h.split('').map((c) => c + c).join('')
  return [0, 2, 4].map((i) => Number.parseInt(h.slice(i, i + 2), 16) / 255)
}
const toHsl = ([r, g, b]) => {
  const max = Math.max(r, g, b)
  const min = Math.min(r, g, b)
  const l = (max + min) / 2
  if (max === min) return [0, 0, l]
  const d = max - min
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min)
  let h = max === r ? (g - b) / d + (g < b ? 6 : 0) : max === g ? (b - r) / d + 2 : (r - g) / d + 4
  return [h / 6, s, l]
}
const toHex = ([h, s, l]) => {
  const hue = (p, q, t) => {
    if (t < 0) t += 1
    if (t > 1) t -= 1
    if (t < 1 / 6) return p + (q - p) * 6 * t
    if (t < 1 / 2) return q
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6
    return p
  }
  let rgb
  if (s === 0) rgb = [l, l, l]
  else {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s
    const p = 2 * l - q
    rgb = [hue(p, q, h + 1 / 3), hue(p, q, h), hue(p, q, h - 1 / 3)]
  }
  return `#${rgb.map((v) => Math.round(Math.min(1, Math.max(0, v)) * 255).toString(16).padStart(2, '0')).join('')}`
}

const TEXT_PROPS = /^(color|fill|stroke|caret-color|-webkit-text-fill-color|text-decoration-color|accent-color)$/

/** The dark-mode colour, or null to keep the original. */
function darkColor(hex, role) {
  const [h, s, l] = toHsl(toRgb(hex))
  if (role === 'text') {
    if (l > 0.8) return null // white text on an accent
    if (s >= 0.45) return toHex([h, Math.min(s, 0.85), Math.max(l, 0.68)])
    return toHex([h, s * 0.6, Math.min(0.92, 1 - l * 0.85)])
  }
  if (l < 0.3) return null // dark surfaces (tooltips) stay dark
  if (s >= 0.45 && l <= 0.75) return null // accent buttons and marks keep their colour
  if (l > 0.75) {
    if (s < 0.35) return toHex([h, s * 0.5, Math.min(0.32, 0.12 + (1 - l) * 1.1)])
    return toHex([h, Math.min(s, 0.45), 0.2])
  }
  return toHex([h, s * 0.6, Math.max(0.3, 1 - l + 0.02)])
}

/** Blackout: the dark surface at about half its lightness. */
function blackoutColor(dark) {
  const [h, s, l] = toHsl(toRgb(dark))
  return toHex([h, s * 0.6, l * 0.5])
}

/** Paper: near-white neutral surfaces become warm paper, or null to keep the original. */
function paperColor(hex, role) {
  if (role !== 'surface') return null
  const [, s, l] = toHsl(toRgb(hex))
  if (l < 0.88 || s >= 0.35) return null
  return toHex([0.117, 0.3, l * 0.94])
}

const palette = new Map()
const COLOR = /#[0-9a-fA-F]{6}\b|#[0-9a-fA-F]{3}\b/g
let changedFiles = 0

for (const file of files(SRC)) {
  const source = readFileSync(file, 'utf8')
  const next = source.replace(/([^{}]+)\{([^{}]*)\}/g, (rule, selector, body) => {
    // Paper in print previews and other "content" surfaces keep their colours.
    if (KEEP_SELECTORS.test(selector)) return rule
    return `${selector}{${body.replace(/([a-z-]+)(\s*:\s*)([^;{}]*?)(;|\n|$)/g, (whole, prop, colon, value, end) => {
      if (prop.startsWith('--') || !COLOR.test(value)) return whole
      COLOR.lastIndex = 0
      const role = TEXT_PROPS.test(prop) ? 'text' : 'surface'
      const replaced = value.replace(COLOR, (hex, offset) => {
        // Already wrapped: var(--dk-…, #hex)
        if (value.slice(Math.max(0, offset - 2), offset) === ', ' && /var\(--dk-[a-z0-9-]+$/.test(value.slice(0, offset - 2))) return hex
        const dark = darkColor(hex, role)
        if (!dark) return hex
        const name = `--dk-${role}-${hex.slice(1).toLowerCase()}`
        palette.set(name, dark)
        return `var(${name}, ${hex})`
      })
      return `${prop}${colon}${replaced}${end}`
    })}}`
  })
  // Collect variables already present from an earlier run.
  for (const m of next.matchAll(/var\((--dk-(text|surface)-([0-9a-f]{3,6})), #[0-9a-fA-F]{3,6}\)/g)) {
    const dark = darkColor(`#${m[3]}`, m[2])
    if (dark) palette.set(m[1], dark)
  }
  if (next !== source) {
    writeFileSync(file, next)
    changedFiles++
  }
}

const sorted = [...palette.entries()].sort(([a], [b]) => a.localeCompare(b))
const lines = sorted.map(([name, value]) => `  ${name}: ${value};`)
const blackout = sorted.filter(([name]) => name.startsWith('--dk-surface-')).map(([name, value]) => `  ${name}: ${blackoutColor(value)};`)
const paper = sorted.flatMap(([name]) => {
  const m = /^--dk-(text|surface)-([0-9a-f]{3,6})$/.exec(name)
  const value = m && paperColor(`#${m[2]}`, m[1])
  return value ? [`  ${name}: ${value};`] : []
})
writeFileSync(
  OUT,
  `/* Generated by scripts/dark-palette.mjs: dark-mode values for colours in the feature style sheets. */\n:root[data-theme='dark'] {\n${lines.join('\n')}\n}\n` +
    `\n/* Blackout and Stealth: darker surfaces on top of dark mode. */\n:root[data-theme='dark']:is([data-variant='blackout'], [data-variant='stealth']) {\n${blackout.join('\n')}\n}\n` +
    `\n/* Paper: near-white surfaces tinted like paper (a light scheme). */\n:root[data-theme='light'][data-variant='paper'] {\n${paper.join('\n')}\n}\n`,
)
console.log(`${changedFiles} style sheets updated, ${palette.size} colours in ${relative(ROOT, OUT)}`)
