import { describe, expect, it } from 'vitest'
import { buildTable } from '../../src/charts/data'
import { createSpec, migrateSpec } from '../../src/charts/model'
import { chartRowFilter, chartRowFilterKey, clearChartRowFilters, onChartRowFilters, setChartRowFilter } from '../../src/charts/row-filters'
import { salesDashboard } from '../../src/dashboard/templates'
import { exportWorkbook, importBytes, readParts } from '../io/helpers'

describe('charts and filtered rows', () => {
  it('leaves hidden and filtered rows out of a chart, as Excel does', () => {
    const values = [['Region', 'Units'], ['East', 10], ['West', 20], ['North', 30]]
    expect(buildTable({ values }).series[0].values).toEqual([10, 20, 30])
    const filtered = buildTable({ values, hiddenRows: new Set([2]) })
    expect(filtered.categories).toEqual(['East', 'North'])
    expect(filtered.series[0].values).toEqual([10, 30])
  })

  it('has an "ignore hidden rows" option that is on unless a chart says otherwise', () => {
    const spec = createSpec({ id: 'c', type: 'column', source: { sheetId: 's', range: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 1 } } })
    expect(spec.includeHidden).toBeUndefined()
    expect(migrateSpec({ ...spec })).not.toHaveProperty('includeHidden')
    expect(migrateSpec({ ...spec, includeHidden: true })?.includeHidden).toBe(true)
    expect(migrateSpec({ ...spec, includeHidden: 'yes' })).not.toHaveProperty('includeHidden')
  })

  it('keeps per-chart slicer filters in memory and announces changes', () => {
    const seen: string[][] = []
    const off = onChartRowFilters((ids) => seen.push(ids))
    setChartRowFilter('c1', new Set([3, 1]))
    setChartRowFilter('c1', new Set([1, 3]))
    expect(chartRowFilterKey('c1')).toBe('1,3')
    expect([...chartRowFilter('c1')!]).toEqual([3, 1])
    setChartRowFilter('c1', new Set())
    expect(chartRowFilter('c1')).toBeUndefined()
    setChartRowFilter('c2', new Set([5]))
    clearChartRowFilters()
    expect(seen).toEqual([['c1'], ['c1'], ['c2'], ['c2']])
    off()
  })

  it('writes the option as c:plotVisOnly and reads it back', async () => {
    const book = salesDashboard()
    const drawings = JSON.parse(book.resources!.find((r) => r.name === 'SHEET_DRAWING_PLUGIN')!.data)
    drawings['sales-dashboard'].data['sales-chart-month'].data.spec.includeHidden = true
    book.resources = book.resources!.map((r) => (r.name === 'SHEET_DRAWING_PLUGIN' ? { ...r, data: JSON.stringify(drawings) } : r))
    const bytes = await exportWorkbook(book)
    const parts = await readParts(bytes)
    const charts = await Promise.all(parts.paths.filter((p) => /^xl\/charts\/chart\d+\.xml$/.test(p)).sort().map((p) => parts.text(p)))
    expect(charts.map((xml) => /<c:plotVisOnly val="(\d)"\/>/.exec(xml)?.[1])).toEqual(['0', '1'])
    const again = await importBytes('again.xlsx', bytes)
    const imported = again.resource<Record<string, { data: Record<string, { componentKey?: string; data?: { spec?: { includeHidden?: boolean; title?: string } } }> }>>('SHEET_DRAWING_PLUGIN')!
    const specs = Object.values(imported[again.sheet('Dashboard').id as string].data).filter((d) => d.componentKey === 'sheet-chart').map((d) => d.data!.spec!)
    expect(specs.map((s) => [s.title, s.includeHidden === true])).toEqual([['Revenue by month', true], ['Revenue by region', false]])
  })
})
