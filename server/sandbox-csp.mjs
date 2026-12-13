// @ts-check
/**
 * Content-Security-Policy for the script sandbox worker (src/scripts/script-sandbox.worker.ts).
 *
 * A dedicated worker loaded from a URL gets the policy sent with its own script, not the
 * page's, so the dev server and the production server send one with every file whose name
 * starts with "script-sandbox": scripts only from this origin (plus run-time compilation,
 * which is how a user's script is turned into a function), and no connections at all unless
 * the workbook allows its scripts to use the network (the app then asks for `?network=1`).
 *
 * This is one of several layers; the worker also removes the network APIs itself before any
 * user code runs (src/scripts/sandbox.ts), which is what protects hosts that send no header.
 *
 * The network switch is honoured only for a page on this machine (`local`, a loopback
 * connection): when the app is shared on the network, another device's sandbox never gets
 * connections, even for a workbook that allows them (server/local-only.mjs).
 *
 * @param {string | undefined} requestUrl
 * @param {{ local?: boolean }} [client] whether the request came from this machine (default true)
 * @returns {string | null}
 */
export function sandboxCsp(requestUrl, client = {}) {
  if (!requestUrl) return null
  let url
  try {
    url = new URL(requestUrl, 'http://localhost')
  } catch {
    return null
  }
  if (!/\/script-sandbox[^/]*$/.test(url.pathname)) return null
  const network = url.searchParams.get('network') === '1' && client.local !== false
  return [
    "default-src 'none'",
    "script-src 'self' 'unsafe-eval'",
    network ? 'connect-src *' : "connect-src 'none'",
  ].join('; ')
}
