#!/usr/bin/env node
/**
 * Draws the installable app's icons in code (no downloads, no image tools):
 * public/icons/icon.svg (also the favicon) plus PNGs at 32, 180 (Apple touch icon), 192 and
 * 512 px and a 512 px maskable one (full-bleed background, artwork inside the 80% safe zone).
 * The design is the Spreads mark in scripts/lib/icon-art.mjs, shared with the Mac app icon
 * (scripts/desktop-icon.mjs) and the app bar's logo (src/app/bar-icons.tsx).
 *
 * Usage: node scripts/pwa-icons.mjs
 */
import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { png, svg } from './lib/icon-art.mjs'

const OUT = fileURLToPath(new URL('../public/icons/', import.meta.url))
mkdirSync(OUT, { recursive: true })

writeFileSync(join(OUT, 'icon.svg'), svg())
writeFileSync(join(OUT, 'icon-32.png'), png(32, 'web'))
writeFileSync(join(OUT, 'apple-touch-icon-180.png'), png(180, 'maskable'))
writeFileSync(join(OUT, 'icon-192.png'), png(192, 'web'))
writeFileSync(join(OUT, 'icon-512.png'), png(512, 'web'))
writeFileSync(join(OUT, 'icon-maskable-512.png'), png(512, 'maskable'))
console.log(`Wrote icons to ${OUT}`)
