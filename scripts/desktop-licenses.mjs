#!/usr/bin/env node
// Writes electron/help/licenses.html, the desktop app's Help › Open-Source Licences… page, from
// the licence fields in node_modules: package.json `dependencies` (the server's runtime packages
// and the client packages Vite bundles into dist/) with everything they depend on, plus Electron.
// A static file in the app (the help window loads only its own folder); rerun after changing
// dependencies: `node scripts/desktop-licenses.mjs` (`--check` exits 1 when the page is stale).
import { readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { collectLicences, licencePage } from './lib/licenses.mjs'

const root = fileURLToPath(new URL('..', import.meta.url))
const pkg = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8'))
const out = join(root, 'electron', 'help', 'licenses.html')

/** @param {string} dir */
const readPackage = (dir) => {
  try {
    return JSON.parse(readFileSync(join(dir, 'package.json'), 'utf8'))
  } catch {
    return null
  }
}

const packages = collectLicences(root.replace(/\/$/, ''), [...Object.keys(pkg.dependencies ?? {}), 'electron'], readPackage, { leaves: ['electron'] })
const html = licencePage(packages, { appName: pkg.build?.productName ?? 'Spreads' })

if (process.argv.includes('--check')) {
  let current = ''
  try {
    current = readFileSync(out, 'utf8')
  } catch {
    // missing: stale
  }
  if (current !== html) {
    console.error('electron/help/licenses.html is out of date: run node scripts/desktop-licenses.mjs')
    process.exit(1)
  }
  console.log(`electron/help/licenses.html is up to date (${packages.length} packages)`)
} else {
  writeFileSync(out, html)
  console.log(`electron/help/licenses.html: ${packages.length} packages`)
}
