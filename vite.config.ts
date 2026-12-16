import { readFileSync } from 'node:fs'
import react from '@vitejs/plugin-react'
import type { Plugin } from 'vite'
import { defineConfig } from 'vitest/config'
import { buildStats } from './scripts/build-stats.mjs'
import { serviceWorker } from './scripts/sw-build.mjs'
import { APP_CSP } from './server/csp.mjs'
import { aiProxyPlugin } from './server/vite-plugin.mjs'

/** The page's policy, shared with the dev server's header (server/csp.mjs). */
const CSP = APP_CSP

/** Adds the Content-Security-Policy to production builds as a meta tag (the dev server sends DEV_CSP as a header). */
function contentSecurityPolicy(): Plugin {
  return {
    name: 'content-security-policy',
    apply: 'build',
    transformIndexHtml: () => [
      { tag: 'meta', attrs: { 'http-equiv': 'Content-Security-Policy', content: CSP }, injectTo: 'head-prepend' },
    ],
  }
}

/** The app's version (package.json), for the local error log and problem reports (src/diagnostics). */
const APP_VERSION = (JSON.parse(readFileSync(new URL('./package.json', import.meta.url), 'utf8')) as { version: string }).version

export default defineConfig({
  define: { __APP_VERSION__: JSON.stringify(APP_VERSION) },
  // Relative asset paths so the same build works on the web and inside the desktop shell.
  base: './',
  // The AI proxy keeps API credentials in the server process; the page calls it at /api/ai/*.
  // The installable app: public/manifest.webmanifest and a hand-written service worker built last
  // into dist/sw.js (src/sw/, scripts/sw-build.mjs); production builds only.
  plugins: [react(), contentSecurityPolicy(), aiProxyPlugin(), buildStats(), serviceWorker()],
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
