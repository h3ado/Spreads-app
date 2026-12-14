import { readFileSync } from 'node:fs'
import react from '@vitejs/plugin-react'
import type { Plugin } from 'vite'
import { VitePWA } from 'vite-plugin-pwa'
import { defineConfig } from 'vitest/config'
import { buildStats, startupFiles } from './scripts/build-stats.mjs'
import { aiProxyPlugin } from './server/vite-plugin.mjs'

const CSP = [
  "default-src 'self'",
  "script-src 'self' 'wasm-unsafe-eval'",
  "style-src 'self' 'unsafe-inline'",
  "img-src 'self' data: blob:",
  "font-src 'self' data:",
  "worker-src 'self' blob:",
  "connect-src 'self' ws: wss: https:",
].join('; ')

/** Adds a Content-Security-Policy to production builds (dev needs inline scripts for hot reload). */
function contentSecurityPolicy(): Plugin {
  return {
    name: 'content-security-policy',
    apply: 'build',
    transformIndexHtml: () => [
      { tag: 'meta', attrs: { 'http-equiv': 'Content-Security-Policy', content: CSP }, injectTo: 'head-prepend' },
    ],
  }
}

/**
 * Installable app (production builds only; the dev server and tests have no service worker).
 * The app shell and code chunks up to 5 MB are precached, plus every chunk needed to start the grid and the
 * formula worker whatever their size (read from the build stats, scripts/build-stats.mjs); larger lazily
 * loaded files (DuckDB, HiGHS and other WebAssembly, Monaco's TypeScript worker, the DuckDB extensions) are
 * cached the first time they are fetched. The local server's /api/ai and /api/market proxies are never cached.
 */
function installableApp() {
  return VitePWA({
    injectRegister: null, // registered by src/app/pwa.ts once the grid is up, only over http(s)
    registerType: 'autoUpdate',
    manifest: {
      name: 'Spreadsheet',
      short_name: 'Spreadsheet',
      description: 'An Excel-class spreadsheet',
      start_url: './',
      scope: './',
      display: 'standalone',
      background_color: '#ffffff',
      theme_color: '#1f6feb',
      icons: [
        { src: 'icons/icon-192.png', sizes: '192x192', type: 'image/png' },
        { src: 'icons/icon-512.png', sizes: '512x512', type: 'image/png' },
        { src: 'icons/icon-maskable-512.png', sizes: '512x512', type: 'image/png', purpose: 'maskable' },
        { src: 'icons/icon.svg', sizes: 'any', type: 'image/svg+xml' },
      ],
      file_handlers: [
        {
          action: './',
          accept: {
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'],
            'application/vnd.ms-excel.sheet.macroEnabled.12': ['.xlsm'],
            'text/csv': ['.csv'],
            'application/vnd.oasis.opendocument.spreadsheet': ['.ods'],
            'application/vnd.apache.parquet': ['.parquet'],
            'application/x-spreadsheet-app': ['.sheet'],
          },
        },
      ],
    } as Record<string, unknown>,
    workbox: {
      globPatterns: ['**/*.{js,css,html,svg,png,ico,woff,woff2,json}'],
      globIgnores: ['**/duckdb-extensions/**', 'maps/**'],
      // The start-up chunks (the app shell, the grid and what it imports, the formula worker) must be
      // precached for offline use; any other file over 5 MB (a lazily loaded chunk) is left to runtime caching below.
      maximumFileSizeToCacheInBytes: 16 * 1024 * 1024,
      manifestTransforms: [
        async (entries) => {
          const startup = startupFiles()
          return { manifest: entries.filter((entry) => entry.size <= 5 * 1024 * 1024 || startup.has(entry.url)), warnings: [] }
        },
      ],
      navigateFallback: 'index.html',
      navigateFallbackDenylist: [/\/api\//],
      cleanupOutdatedCaches: true,
      runtimeCaching: [
        { urlPattern: ({ url }) => url.pathname.includes('/api/'), handler: 'NetworkOnly' },
        {
          urlPattern: ({ url, sameOrigin }) => sameOrigin && /\.(wasm|js|duckdb_extension(\.wasm)?|data)$/.test(url.pathname),
          handler: 'CacheFirst',
          options: { cacheName: 'large-assets', expiration: { maxEntries: 60 } },
        },
      ],
    },
  })
}

/** The app's version (package.json), for the local error log and problem reports (src/diagnostics). */
const APP_VERSION = (JSON.parse(readFileSync(new URL('./package.json', import.meta.url), 'utf8')) as { version: string }).version

export default defineConfig({
  define: { __APP_VERSION__: JSON.stringify(APP_VERSION) },
  // Relative asset paths so the same build works on the web and inside the desktop shell.
  base: './',
  // The AI proxy keeps API credentials in the server process; the page calls it at /api/ai/*.
  plugins: [react(), contentSecurityPolicy(), aiProxyPlugin(), installableApp(), buildStats()],
  server: { port: 5173, strictPort: true },
  // Dev server: scan every source file up front (workers and modules reached only through import() too), so
  // the first run after an install finds every dependency before the page loads. Otherwise Vite discovers
  // one later, re-optimises and reloads the page mid-session (the e2e suite's first run used to fail so).
  optimizeDeps: {
    entries: ['index.html', 'src/**/*.{ts,tsx}'],
    holdUntilCrawlEnd: true,
  },
  worker: { format: 'es' },
  build: { target: 'es2022', chunkSizeWarningLimit: 6000, sourcemap: !!process.env.SOURCEMAP },
  test: { environment: 'node', include: ['tests/**/*.test.ts'] },
})
