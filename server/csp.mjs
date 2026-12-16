// @ts-check
/**
 * The page's Content-Security-Policy. Production builds carry APP_CSP as a <meta>
 * tag (vite.config.ts); the dev server sends DEV_CSP as a header with the page,
 * which is the same policy plus what Vite's hot reload needs (React Refresh's
 * inline preamble). Either way: scripts only from the app's origin, pictures only
 * from the app, `data:` and `blob:` (so =IMAGE() and drawings cannot fetch from
 * other sites), connections only to the app's own server, no plugins, no other
 * sites in frames, and (header only) no other site may frame the app.
 *
 * Workers loaded from a URL get the policy of their own response, not the page's:
 * the script sandbox has its own (server/sandbox-csp.mjs).
 */

const COMMON = [
  "style-src 'self' 'unsafe-inline'",
  "img-src 'self' data: blob:",
  "font-src 'self' data:",
  "worker-src 'self' blob:",
  // The page talks only to its own server (the API and the collaboration socket; CSP 3 'self'
  // covers ws:/wss: on the same host). Data from elsewhere goes through the server's guarded
  // fetch (server/connections/net.mjs), never straight from the page.
  "connect-src 'self'",
  "object-src 'none'",
  "base-uri 'self'",
]

export const APP_CSP = ["default-src 'self'", "script-src 'self' 'wasm-unsafe-eval'", ...COMMON].join('; ')

/**
 * The production server sends APP_CSP as a header with every page too, plus what only a header can
 * say: no other site may frame the app (clickjacking). A <meta> policy cannot carry frame-ancestors
 * (browsers ignore it there with a console error), so the build's meta tag keeps APP_CSP.
 */
export const APP_CSP_HEADER = [APP_CSP, "frame-ancestors 'self'"].join('; ')

export const DEV_CSP = [
  "default-src 'self'",
  // React Refresh injects one inline module script into the page in development.
  "script-src 'self' 'unsafe-inline' 'wasm-unsafe-eval'",
  ...COMMON,
  "frame-ancestors 'self'",
].join('; ')

/** Headers every page and file from the app's servers carries. */
export const PAGE_HEADERS = /** @type {const} */ ({
  'x-content-type-options': 'nosniff',
  'x-frame-options': 'SAMEORIGIN',
  'referrer-policy': 'same-origin',
})

/**
 * Whether a request is for a page (a document or frame), which is what a CSP header
 * applies to. Scripts, styles and API calls are left alone.
 * @param {{ url?: string, headers: Record<string, string | string[] | undefined> }} req
 */
export function isDocumentRequest(req) {
  const dest = req.headers['sec-fetch-dest']
  if (dest === 'document' || dest === 'iframe' || dest === 'frame') return true
  if (dest) return false
  // No Fetch Metadata (older clients, tests): judge by the path.
  const path = String(req.url ?? '/').split('?')[0]
  return path === '/' || path.endsWith('.html')
}
