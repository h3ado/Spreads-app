/**
 * Insert › Recommended PivotTables: two or three sensible pivots of a block of data with a header
 * row, chosen from the kinds of its columns (text or date columns with few distinct values group
 * the rows; number columns are summed). Each comes with a small preview. Pure.
 */
export type Scalar = string | number | boolean | null

export interface PivotIdea {
  title: string
  rows: string[]
  columns: string[]
  values: Array<{ column: string; aggregate: 'sum' | 'count' }>
  /** The first rows of the result: a header row, then label and value(s). */
  preview: string[][]
}

interface ColumnInfo {
  name: string
  index: number
  kind: 'number' | 'text'
  distinct: number
}

/** Columns worth grouping by have between 2 and this many distinct values. */
const MAX_GROUPS = 50

function describe(header: Scalar[], body: Scalar[][], isDate: readonly boolean[] = []): ColumnInfo[] {
  const out: ColumnInfo[] = []
  header.forEach((raw, index) => {
    const name = raw === null || raw === undefined ? '' : String(raw).trim()
    if (!name) return
    let numbers = 0
    let filled = 0
    const seen = new Set<string>()
    for (const row of body) {
      const value = row[index]
      if (value === null || value === undefined || value === '') continue
      filled++
      if (typeof value === 'number') numbers++
      if (seen.size <= MAX_GROUPS) seen.add(String(value))
    }
    if (!filled) return
    // Dates are numbers in the grid but group like labels.
    const kind = !isDate[index] && numbers / filled >= 0.8 ? 'number' : 'text'
    out.push({ name, index, kind, distinct: seen.size })
  })
  return out
}

function preview(body: Scalar[][], group: ColumnInfo, value: ColumnInfo | null, title: string): string[][] {
  const totals = new Map<string, number>()
  for (const row of body) {
    const key = row[group.index]
    if (key === null || key === undefined || key === '') continue
    const amount = value ? (typeof row[value.index] === 'number' ? (row[value.index] as number) : 0) : 1
    totals.set(String(key), (totals.get(String(key)) ?? 0) + amount)
  }
  const format = (n: number) => (Number.isInteger(n) ? String(n) : n.toLocaleString('en-US', { maximumFractionDigits: 2 }))
  const rows = [...totals.entries()].slice(0, 4).map(([key, total]) => [key, format(total)])
  if (totals.size > 4) rows.push(['…', '…'])
  return [[group.name, title], ...rows]
}

/** Up to three ideas, best first. `rows[0]` is the header row. */
export function recommendPivots(rows: Scalar[][], isDate: readonly boolean[] = []): PivotIdea[] {
  if (rows.length < 2) return []
  const [header, ...body] = rows
  const columns = describe(header, body, isDate)
  const groups = columns.filter((c) => c.kind === 'text' && c.distinct >= 2 && c.distinct <= MAX_GROUPS).sort((a, b) => a.distinct - b.distinct || a.index - b.index)
  const numbers = columns.filter((c) => c.kind === 'number')
  const ideas: PivotIdea[] = []
  const first = groups[0]
  if (!first) return []
  const amount = numbers[0] ?? null
  if (amount) {
    ideas.push({
      title: `Sum of ${amount.name} by ${first.name}`,
      rows: [first.name], columns: [], values: [{ column: amount.name, aggregate: 'sum' }],
      preview: preview(body, first, amount, `Sum of ${amount.name}`),
    })
    const second = groups[1]
    if (second) {
      // The field with fewer items goes across, as headings.
      ideas.push({
        title: `Sum of ${amount.name} by ${second.name} and ${first.name}`,
        rows: [second.name], columns: [first.name], values: [{ column: amount.name, aggregate: 'sum' }],
        preview: preview(body, second, amount, `Sum of ${amount.name}`),
      })
    }
  }
  ideas.push({
    title: `Count of ${first.name}`,
    rows: [first.name], columns: [], values: [{ column: first.name, aggregate: 'count' }],
    preview: preview(body, first, null, `Count of ${first.name}`),
  })
  if (ideas.length < 3 && amount && numbers[1]) {
    ideas.push({
      title: `Sum of ${numbers[1].name} by ${first.name}`,
      rows: [first.name], columns: [], values: [{ column: numbers[1].name, aggregate: 'sum' }],
      preview: preview(body, first, numbers[1], `Sum of ${numbers[1].name}`),
    })
  }
  return ideas.slice(0, 3)
}
