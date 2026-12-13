// @ts-check
/**
 * Endpoints that act with the owner's credentials or reach the owner's network
 * answer only clients on this machine (a loopback connection), whatever the bind
 * address or allowed host names say: the AI proxy (/api/ai, spends the owner's
 * Claude credits), market data (/api/market, the owner's provider key), data
 * connections (/api/connections, secrets in .env.local and the owner's network)
 * and the script sandbox's network switch (server/sandbox-csp.mjs).
 *
 * The check is on the TCP peer address, which a remote client cannot choose;
 * headers (Host, X-Forwarded-For…) are not trusted for it.
 */

/** Whether an address (as Node reports it) is a loopback address. @param {string | undefined | null} address */
export function isLoopbackAddress(address) {
  if (!address) return false
  const ip = address.toLowerCase().replace(/^::ffff:/, '')
  if (ip === '::1') return true
  return /^127\.\d{1,3}\.\d{1,3}\.\d{1,3}$/.test(ip)
}

/** Whether a request arrived over a loopback connection (from this machine). @param {{ socket?: { remoteAddress?: string | null } | null }} req */
export function isLoopbackRequest(req) {
  return isLoopbackAddress(req.socket?.remoteAddress)
}

export const LOCAL_ONLY_MESSAGE = 'This feature works only on the computer running the app; it is not shared on the network.'
