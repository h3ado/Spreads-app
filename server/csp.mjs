// @ts-check
/**
 * The page's Content-Security-Policy. Production builds carry APP_CSP as a <meta>
 * tag (vite.config.ts); the dev server sends DEV_CSP as a header with the page,
 * which is the same policy plus what Vite's hot reload needs (React Refresh's
 * inline preamble). Either way: scripts only from the app's origin, pictures only
 * from the app, `data:` and `blob:` (so =IMAGE() and drawings cannot fetch from
 * other sites), no plugins, no other sites in frames.
 *
 * Workers loaded from a URL get the policy of their own response, not the page's:
 * the script sandbox has its own (server/sandbox-csp.mjs).
 */

const COMMON = [
  "style-src 'self' 'unsafe-inline'",
  "img-src 'self' data: blob:",
  "font-src 'self' data:",
  "worker-src 'self' blob:",
  "connect-src 'self' ws: wss: https:",
]

export const APP_CSP = ["default-src 'self'", "script-src 'self' 'wasm-unsafe-eval'", ...COMMON].join('; ')

export const DEV_CSP = [
  "default-src 'self'",
  // React Refresh injects one inline module script into the page in development.
  "script-src 'self' 'unsafe-inline' 'wasm-unsafe-eval'",
  ...COMMON,
  "object-src 'none'",
  "base-uri 'self'",
].join('; ')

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
