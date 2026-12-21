/**
 * FIFO cost basis, the reference the portfolio builder's formulas are tested against
 * (tests/finance/portfolio.test.ts). Pure: no Univer imports.
 *
 * Rules (the same ones the Holdings sheet's helper columns follow, ./plan.ts):
 * - Lots are taken in ROW ORDER (keep them in date order). Tickers and sides compare without
 *   regard to case, as SUMIFS does; a side other than Buy/Sell is ignored.
 * - A buy's cost is quantity × price + fees: fees are ADDED TO COST.
 * - A sell's proceeds are quantity × price − fees: fees are DEDUCTED FROM PROCEEDS.
 * - A sell consumes the oldest units still held first; its cost is the cost of those units at
 *   each lot's unit cost ((qty × price + fees) ÷ qty); realised P&L = proceeds − that cost.
 * - A sell larger than the units held at that point is flagged `oversold` (the integrity rule
 *   `portfolio-checks` reports it); only the units held are costed.
 *
 * Per ticker: quantity held, the remaining cost basis (cost of the units still held), the
 * average cost (remaining cost ÷ quantity) and realised P&L.
 */

export type Side = 'Buy' | 'Sell'

export interface Lot {
  /** Any date text or serial; not used for ordering (row order is). */
  date?: string | number
  ticker: string
  side: Side | string
  quantity: number
  price: number
  fees?: number
  note?: string
}

export interface SaleResult {
  /** Index of the sell in the lots. */
  index: number
  ticker: string
  quantity: number
  /** FIFO cost of the units sold. */
  cost: number
  proceeds: number
  realised: number
  oversold: boolean
}

export interface Position {
  /** As first written (later lots may differ in case). */
  ticker: string
  quantity: number
  /** Cost of the units still held. */
  cost: number
  /** cost ÷ quantity, or 0 with nothing held. */
  averageCost: number
  realised: number
  /** Total cost of every buy (quantity × price + fees). */
  bought: number
}

export interface FifoResult {
  positions: Position[]
  sales: SaleResult[]
  /** Indexes of sells larger than the holding at that point. */
  oversold: number[]
}

const sideOf = (side: string): Side | null => {
  const s = side.trim().toLowerCase()
  return s === 'buy' ? 'Buy' : s === 'sell' ? 'Sell' : null
}

/** FIFO over the lots, in row order. */
export function fifo(lots: readonly Lot[]): FifoResult {
  const queues = new Map<string, Array<{ quantity: number; unitCost: number }>>()
  const positions = new Map<string, Position>()
  const sales: SaleResult[] = []
  const oversold: number[] = []
  lots.forEach((lot, index) => {
    const side = sideOf(lot.side)
    if (!lot.ticker || !side) return
    const key = lot.ticker.toUpperCase()
    const fees = lot.fees ?? 0
    const position = positions.get(key) ?? { ticker: lot.ticker, quantity: 0, cost: 0, averageCost: 0, realised: 0, bought: 0 }
    positions.set(key, position)
    const queue = queues.get(key) ?? []
    queues.set(key, queue)
    if (side === 'Buy') {
      const cost = lot.quantity * lot.price + fees
      position.bought += cost
      if (lot.quantity > 0) queue.push({ quantity: lot.quantity, unitCost: cost / lot.quantity })
      position.quantity += lot.quantity
      position.cost += cost
      return
    }
    let left = lot.quantity
    let cost = 0
    while (left > 1e-12 && queue.length) {
      const head = queue[0]
      const take = Math.min(left, head.quantity)
      cost += take * head.unitCost
      head.quantity -= take
      left -= take
      if (head.quantity <= 1e-12) queue.shift()
    }
    const short = left > 1e-6
    if (short) oversold.push(index)
    const proceeds = lot.quantity * lot.price - fees
    position.quantity -= lot.quantity
    position.cost -= cost
    position.realised += proceeds - cost
    sales.push({ index, ticker: lot.ticker, quantity: lot.quantity, cost, proceeds, realised: proceeds - cost, oversold: short })
  })
  for (const p of positions.values()) {
    if (Math.abs(p.cost) < 1e-9) p.cost = 0
    p.averageCost = p.quantity > 1e-12 ? p.cost / p.quantity : 0
  }
  return { positions: [...positions.values()], sales, oversold }
}

/** Positions sorted by ticker (as the Portfolio sheet lists them: SORT(UNIQUE(…))). */
export function positionsByTicker(lots: readonly Lot[]): Position[] {
  return fifo(lots).positions.sort((a, b) => a.ticker.toUpperCase().localeCompare(b.ticker.toUpperCase()))
}
