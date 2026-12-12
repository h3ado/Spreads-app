import react from '@vitejs/plugin-react'
import type { Plugin } from 'vite'
import { VitePWA } from 'vite-plugin-pwa'
import { defineConfig } from 'vitest/config'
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
 * The app shell and code chunks up to 5 MB are precached (plus the main bundle); larger files (DuckDB, HiGHS and
 * other WebAssembly, the DuckDB extensions) are cached the first time they are fetched.
 * The local server's /api/ai and /api/market proxies are never cached.
 */
function installableApp() {
  return VitePWA({
    injectRegister: null, // registered in src/main.tsx, only over http(s) (not in the desktop shell)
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
      // The main bundle (the grid itself, ~8.5 MB) must be precached for offline use; any other
      // file over 5 MB (a lazily loaded chunk) is left to runtime caching below.
      maximumFileSizeToCacheInBytes: 16 * 1024 * 1024,
      manifestTransforms: [
        async (entries) => ({
          manifest: entries.filter((entry) => entry.size <= 5 * 1024 * 1024 || /(^|\/)index-[\w-]+\.js$/.test(entry.url)),
          warnings: [],
        }),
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

export default defineConfig({
  // Relative asset paths so the same build works on the web and inside the desktop shell.
  base: './',
  // The AI proxy keeps API credentials in the server process; the page calls it at /api/ai/*.
  plugins: [react(), contentSecurityPolicy(), aiProxyPlugin(), installableApp()],
  server: { port: 5173, strictPort: true },
  worker: { format: 'es' },
  build: { target: 'es2022', chunkSizeWarningLimit: 6000 },
  test: { environment: 'node', include: ['tests/**/*.test.ts'] },
})
