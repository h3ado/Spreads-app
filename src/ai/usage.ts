/**
 * Token usage per conversation and a cost estimate from list prices (per million
 * tokens; cache writes at the 5-minute rate). An estimate only: the bill is the
 * source of truth.
 */
import type Anthropic from '@anthropic-ai/sdk'

export interface UsageTotals {
  input: number
  output: number
  cacheRead: number
  cacheWrite: number
  cost: number
}

interface Price {
  input: number
  output: number
  cacheRead: number
  cacheWrite: number
}

export const PRICES: Record<string, Price> = {
  'claude-opus-5-5': { input: 4, output: 20, cacheRead: 0.2, cacheWrite: 5 },
  // Fallback models a refusal may be re-run on.
  'claude-opus-5': { input: 5, output: 25, cacheRead: 0.5, cacheWrite: 6.25 },
  'claude-opus-4-8': { input: 5, output: 25, cacheRead: 0.5, cacheWrite: 6.25 },
}

export const EMPTY_USAGE: UsageTotals = { input: 0, output: 0, cacheRead: 0, cacheWrite: 0, cost: 0 }

export function addUsage(totals: UsageTotals, usage: Anthropic.Beta.BetaUsage | null | undefined, model: string): UsageTotals {
  if (!usage) return totals
  const price = PRICES[model] ?? PRICES['claude-opus-5-5']
  const input = usage.input_tokens ?? 0
  const output = usage.output_tokens ?? 0
  const cacheRead = usage.cache_read_input_tokens ?? 0
  const cacheWrite = usage.cache_creation_input_tokens ?? 0
  const cost = (input * price.input + output * price.output + cacheRead * price.cacheRead + cacheWrite * price.cacheWrite) / 1e6
  return {
    input: totals.input + input,
    output: totals.output + output,
    cacheRead: totals.cacheRead + cacheRead,
    cacheWrite: totals.cacheWrite + cacheWrite,
    cost: totals.cost + cost,
  }
}

const compact = (n: number) => (n >= 1e6 ? `${(n / 1e6).toFixed(1)}M` : n >= 1e3 ? `${(n / 1e3).toFixed(1)}k` : String(n))

export function formatUsage(totals: UsageTotals): string {
  const cost = totals.cost < 0.01 && totals.cost > 0 ? '<$0.01' : `$${totals.cost.toFixed(2)}`
  return `${compact(totals.input + totals.cacheWrite)} in · ${compact(totals.output)} out · ${compact(totals.cacheRead)} cached · ${cost} (estimate)`
}
