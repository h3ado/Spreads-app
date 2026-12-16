/** The chart offered when the user inserts one without choosing a type, picked from the shape of the data. */
import type { ChartTable } from './data'
import type { ChartType } from './model'
import { guessStockSubtype } from './options/stock'

export interface Recommendation {
  type: ChartType
  subtype: string
}

/** Slices beyond this cannot be compared by eye; a column chart ranks them better. */
const MAX_PIE_SLICES = 6

export function recommendChart(table: ChartTable): Recommendation {
  const names = table.series.map((series) => series.name.trim().toLowerCase())
  const has = (prefix: string) => names.some((name) => name.startsWith(prefix))

  // Price columns named as such are a stock chart, whatever else is true of the data.
  if (has('high') && has('low') && has('clos')) {
    return { type: 'stock', subtype: guessStockSubtype(table) }
  }

  // Dates (or years) down the side are a trend over time.
  if (table.categoryKind === 'date' || (table.categoryKind === 'number' && table.hasCategories)) {
    return { type: 'line', subtype: 'plain' }
  }

  if (table.categoryKind === 'text') {
    if (table.series.length === 1) {
      const values = table.series[0].values.filter((value): value is number => value !== null)
      const parts = values.length >= 2 && values.length <= MAX_PIE_SLICES && values.every((value) => value > 0)
      // Parts of a whole, and few enough to compare: a pie. Otherwise columns.
      if (parts && values.length === table.rowCount) return { type: 'pie', subtype: 'pie' }
    }
    return { type: 'column', subtype: 'clustered' }
  }

  // Two columns of numbers and no labels: one against the other.
  if (!table.hasCategories && table.series.length === 2) return { type: 'scatter', subtype: 'markers' }

  return { type: 'column', subtype: 'clustered' }
}
