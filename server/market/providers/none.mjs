// @ts-check
/**
 * The default provider: no market data. Every request fails with `not-configured`,
 * which the cells show as #N/A with the message pointing at docs/market-data.md.
 * Choose a real provider by adding `server/market/providers/<name>.mjs` and setting
 * MARKET_PROVIDER=<name> (and MARKET_API_KEY if it needs one) in `.env.local`.
 */
import { MarketError, NOT_CONFIGURED_MESSAGE } from '../provider.mjs'

/** @returns {import('../provider.mjs').MarketProvider & { fx: NonNullable<import('../provider.mjs').MarketProvider['fx']> }} */
export function createProvider() {
  const fail = async () => {
    throw new MarketError('not-configured', NOT_CONFIGURED_MESSAGE)
  }
  return { name: 'none', history: fail, quote: fail, fx: fail }
}
