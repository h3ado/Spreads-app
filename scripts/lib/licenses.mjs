// The open-source licences page of the desktop app (electron/help/licenses.html): every package
// the app ships — the runtime and bundled client dependencies in package.json `dependencies`,
// everything they depend on, and Electron itself — with its version and licence as its own
// package.json states them. Pure apart from `readPackage`, so tests drive it with a fake tree.
import { dirname, join } from 'node:path'

/**
 * @typedef {{ name: string, version: string, license: string, url: string | null }} PackageLicence
 * @typedef {{ name?: string, version?: string, license?: unknown, licenses?: unknown, homepage?: unknown, repository?: unknown, dependencies?: Record<string, string>, optionalDependencies?: Record<string, string> }} PackageJson
 */

/** A package.json licence field as text (SPDX expression, the old object and array forms). @param {PackageJson} pkg */
export function licenceOf(pkg) {
  const one = (/** @type {unknown} */ l) => (typeof l === 'string' ? l : l && typeof l === 'object' && typeof (/** @type {any} */ (l).type) === 'string' ? /** @type {any} */ (l).type : null)
  const direct = one(pkg.license)
  if (direct) return direct
  if (Array.isArray(pkg.licenses)) {
    const all = pkg.licenses.map(one).filter(Boolean)
    if (all.length) return all.length > 1 ? `(${all.join(' OR ')})` : /** @type {string} */ (all[0])
  }
  return 'Not stated (see the package)'
}

/** An https link for the package: its homepage, else its repository. @param {PackageJson} pkg */
export function urlOf(pkg) {
  const clean = (/** @type {unknown} */ u) => {
    if (typeof u !== 'string') return null
    let url = u.trim().replace(/^git\+/, '').replace(/\.git(#.*)?$/, '').replace(/^git:\/\//, 'https://').replace(/^ssh:\/\/git@/, 'https://').replace(/^git@([^:]+):/, 'https://$1/')
    if (/^github:/.test(url)) url = `https://github.com/${url.slice(7)}`
    else if (/^[\w.-]+\/[\w.-]+$/.test(url)) url = `https://github.com/${url}`
    try {
      const parsed = new URL(url)
      if (parsed.protocol !== 'https:' && parsed.protocol !== 'http:') return null
      parsed.protocol = 'https:'
      return parsed.href
    } catch {
      return null
    }
  }
  const repo = pkg.repository && typeof pkg.repository === 'object' ? /** @type {any} */ (pkg.repository).url : pkg.repository
  return clean(pkg.homepage) ?? clean(repo)
}

/**
 * Walks the dependency tree from `roots` the way Node resolves packages (a nested node_modules
 * first, then each parent's). `readPackage(dir)` returns that folder's package.json or null.
 * @param {string} rootDir the project folder (holding node_modules)
 * @param {string[]} roots package names to start from
 * @param {(dir: string) => PackageJson | null} readPackage
 * @param {{ leaves?: string[] }} [options] packages listed without their dependencies (Electron: its own are build tools)
 * @returns {PackageLicence[]} sorted by name, one entry per name@version
 */
export function collectLicences(rootDir, roots, readPackage, options = {}) {
  const leaves = new Set(options.leaves ?? [])
  /** @type {Map<string, PackageLicence>} */
  const found = new Map()
  const visited = new Set()
  /** @param {string} name @param {string} fromDir */
  const resolve = (name, fromDir) => {
    let dir = fromDir
    for (;;) {
      const candidate = join(dir, 'node_modules', name)
      const pkg = readPackage(candidate)
      if (pkg) return { dir: candidate, pkg }
      if (dir === rootDir || dirname(dir) === dir) return null
      dir = dirname(dir)
      // Skip the node_modules folder itself (…/node_modules/@scope or …/node_modules).
      while (/[\\/]node_modules$/.test(dir) || /[\\/]node_modules[\\/]@[^\\/]+$/.test(dir)) dir = dirname(dir)
    }
  }
  /** @type {Array<{ name: string, from: string }>} */
  const queue = roots.map((name) => ({ name, from: rootDir }))
  while (queue.length) {
    const { name, from } = /** @type {{ name: string, from: string }} */ (queue.shift())
    const hit = resolve(name, from)
    if (!hit || visited.has(hit.dir)) continue
    visited.add(hit.dir)
    const version = typeof hit.pkg.version === 'string' ? hit.pkg.version : '?'
    const key = `${name}@${version}`
    if (!found.has(key)) found.set(key, { name, version, license: licenceOf(hit.pkg), url: urlOf(hit.pkg) })
    if (leaves.has(name)) continue
    for (const dep of Object.keys({ ...(hit.pkg.dependencies ?? {}), ...(hit.pkg.optionalDependencies ?? {}) })) queue.push({ name: dep, from: hit.dir })
  }
  return [...found.values()].sort((a, b) => a.name.localeCompare(b.name) || a.version.localeCompare(b.version))
}

const escapeHtml = (/** @type {string} */ s) => s.replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c] ?? c)

/**
 * The static page: a table of packages, licences counted at the top. Links open in the default
 * browser (the help window sends every outside link there).
 * @param {PackageLicence[]} packages @param {{ appName: string }} app
 */
export function licencePage(packages, app) {
  /** @type {Map<string, number>} */
  const counts = new Map()
  for (const p of packages) counts.set(p.license, (counts.get(p.license) ?? 0) + 1)
  const summary = [...counts.entries()].sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0])).map(([l, n]) => `${escapeHtml(l)} (${n})`).join(', ')
  const rows = packages.map((p) => `      <tr><th scope="row">${p.url ? `<a href="${escapeHtml(p.url)}">${escapeHtml(p.name)}</a>` : escapeHtml(p.name)}</th><td>${escapeHtml(p.version)}</td><td>${escapeHtml(p.license)}</td></tr>`).join('\n')
  return `<!doctype html>
<html lang="en">
<head>
  <meta charset="utf-8">
  <!-- Generated by scripts/desktop-licenses.mjs from node_modules; do not edit by hand. -->
  <meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'self'; img-src 'self'; base-uri 'none'; form-action 'none'">
  <meta name="referrer" content="no-referrer">
  <title>Open-Source Licences</title>
  <link rel="stylesheet" href="help.css">
</head>
<body>
  <main>
    <p class="crumbs"><a href="help.html">Spreads Help</a></p>
    <h1>Open-source licences</h1>
    <p>${escapeHtml(app.appName)} is built from the open-source packages below, each used under its own licence as its package states it. Names link to each project’s page, which opens in your web browser.</p>
    <p>Electron includes Chromium and Node.js, whose own third-party notices ship with every <a href="https://github.com/electron/electron/releases">Electron release</a> (LICENSES.chromium.html).</p>
    <p><strong>${packages.length} packages:</strong> ${summary}.</p>
    <table>
      <caption>Packages, versions and licences</caption>
      <thead><tr><th scope="col">Package</th><th scope="col">Version</th><th scope="col">Licence</th></tr></thead>
      <tbody>
${rows}
      </tbody>
    </table>
  </main>
</body>
</html>
`
}
