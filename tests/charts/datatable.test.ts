import { describe, expect, it } from 'vitest'
import { createSpec, dataTableShown, defaultDataTable, migrateSpec, supportsDataTable } from '../../src/charts/model'
import { buildOption } from '../../src/charts/options'
import { setChartTheme, THEMES } from '../../src/charts/options/common'
import { ROW_HEIGHT } from '../../src/charts/options/datatable'
import { axis, REGIONS, specOf, tableOf } from './helpers'

type Graphic = { type: string; x?: number; y?: number; style?: { text?: string; fill?: string; stroke?: string }; shape?: Record<string, number> }

const money = tableOf(REGIONS, {}, { 1: '$#,##0', 2: '$#,##0', 3: '0.0' })
const env = { width: 600, height: 360 }
const on = (extra: Partial<ReturnType<typeof defaultDataTable>> = {}) => ({ dataTable: { ...defaultDataTable(), show: true, ...extra } })
const graphics = (option: Record<string, unknown>) => (option.graphic ?? []) as Graphic[]
const texts = (option: Record<string, unknown>) => graphics(option).filter((g) => g.type === 'text')
const textAt = (option: Record<string, unknown>, text: string) => texts(option).find((g) => g.style?.text === text)

describe('data table in the spec', () => {
  it('is off by default with Excel\'s "with legend keys" settings', () => {
    const spec = createSpec({ id: 'c', type: 'column', source: { sheetId: 's', range: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 3 } } })
    expect(spec.dataTable).toEqual({ show: false, horizontalBorders: true, verticalBorders: true, outline: true, showLegendKeys: true })
    expect(dataTableShown(spec)).toBe(false)
  })

  it('migrates old specs: missing, the early boolean, and partial objects', () => {
    const source = { sheetId: 's', range: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 3 } }
    expect(migrateSpec({ version: 1, id: 'a', type: 'line', source })?.dataTable).toEqual(defaultDataTable())
    expect(migrateSpec({ version: 2, id: 'a', type: 'line', source, dataTable: false })?.dataTable).toEqual(defaultDataTable())
    expect(migrateSpec({ version: 2, id: 'a', type: 'line', source, dataTable: true })?.dataTable).toEqual({ ...defaultDataTable(), show: true })
    expect(migrateSpec({ version: 2, id: 'a', type: 'line', source, dataTable: { show: true, outline: false, showLegendKeys: 'x' } })?.dataTable)
      .toEqual({ show: true, horizontalBorders: true, verticalBorders: true, outline: false, showLegendKeys: true })
    const spec = specOf('column', 'clustered', on({ verticalBorders: false }))
    expect(migrateSpec(JSON.parse(JSON.stringify(spec)))?.dataTable).toEqual(spec.dataTable)
  })

  it('only applies to category charts', () => {
    expect((['column', 'bar', 'line', 'area', 'combo'] as const).every((t) => supportsDataTable(t))).toBe(true)
    expect(supportsDataTable('pie')).toBe(false)
    expect(supportsDataTable('scatter')).toBe(false)
    expect(dataTableShown(specOf('pie', 'pie', on()))).toBe(false)
    expect(buildOption(specOf('pie', 'pie', on()), money, env).graphic).toBeUndefined()
  })
})

describe('data table drawing', () => {
  it('draws a header of categories and a row per series with formatted values', () => {
    const option = buildOption(specOf('column', 'clustered', on()), money, env)
    for (const name of ['North', 'South', 'East', 'West', 'Q1', 'Q2', 'Q3']) expect(textAt(option, name)).toBeDefined()
    expect(textAt(option, '$12,000')).toBeDefined()
    expect(textAt(option, '$9,500')).toBeDefined()
    expect(textAt(option, '17500.0')).toBeDefined()
  })

  it('aligns each column under its category slot and shrinks the plot to make room', () => {
    const option = buildOption(specOf('column', 'clustered', on()), money, env)
    const grid = option.grid as { left: number; right: number; bottom: number; outerBoundsMode: string }
    expect(grid.outerBoundsMode).toBe('none')
    // Header and three series rows above the frame's bottom margin (no legend: the keys replace it).
    expect(grid.bottom).toBe(14 + ROW_HEIGHT * 4)
    const withLegend = buildOption(specOf('column', 'clustered', on({ showLegendKeys: false })), money, env)
    expect((withLegend.grid as { bottom: number }).bottom).toBe(40 + ROW_HEIGHT * 4)
    const step = (env.width - grid.left - grid.right) / 4
    const header = ['North', 'South', 'East', 'West'].map((name) => textAt(option, name)!)
    header.forEach((g, i) => expect(g.x).toBeCloseTo(grid.left + (i + 0.5) * step, 6))
    // The values of a category sit in the same column as its header.
    expect(textAt(option, '$14,000')!.x).toBeCloseTo(header[2].x!, 6)
    // Header row directly under the plot.
    expect(header[0].y).toBeCloseTo(env.height - grid.bottom + ROW_HEIGHT / 2, 6)
  })

  it('runs right to left when the categories are reversed', () => {
    const option = buildOption(specOf('column', 'clustered', { ...on(), axes: { ...specOf('column').axes, x: { ...specOf('column').axes.x, reverse: true } } }), money, env)
    expect(textAt(option, 'North')!.x!).toBeGreaterThan(textAt(option, 'West')!.x!)
  })

  it('hides the category labels and, with legend keys, the legend', () => {
    const option = buildOption(specOf('column', 'clustered', on()), money, env)
    expect((axis(option, 'xAxis').axisLabel as { show?: boolean }).show).toBe(false)
    expect(option.legend).toBeUndefined()
    expect(graphics(option).filter((g) => g.type === 'rect')).toHaveLength(3)
    const noKeys = buildOption(specOf('column', 'clustered', on({ showLegendKeys: false })), money, env)
    expect(noKeys.legend).toBeDefined()
    expect(graphics(noKeys).filter((g) => g.type === 'rect')).toHaveLength(0)
  })

  it('draws only the borders that are on', () => {
    const all = graphics(buildOption(specOf('column', 'clustered', on()), money, env))
    expect(all.some((g) => g.type === 'polygon')).toBe(true)
    // 3 row separators + top edge, 4 column edges.
    expect(all.filter((g) => g.type === 'line')).toHaveLength(8)
    const none = graphics(buildOption(specOf('column', 'clustered', on({ horizontalBorders: false, verticalBorders: false, outline: false })), money, env))
    expect(none.filter((g) => g.type === 'line' || g.type === 'polygon')).toHaveLength(0)
  })

  it('puts line points in the middle of their columns and keeps raw values on 100% charts', () => {
    const line = buildOption(specOf('line', 'plain', on()), money, env)
    expect((axis(line, 'xAxis') as unknown as { boundaryGap: boolean }).boundaryGap).toBe(true)
    const percent = buildOption(specOf('column', 'percent', on()), money, env)
    expect(textAt(percent, '$12,000')).toBeDefined()
  })

  it('keeps the category labels of bar charts and draws the table under the value axis', () => {
    const option = buildOption(specOf('bar', 'clustered', on()), money, env)
    expect((axis(option, 'yAxis').axisLabel as { show?: boolean }).show).not.toBe(false)
    const grid = option.grid as { bottom: number }
    expect(textAt(option, 'North')!.y!).toBeGreaterThan(env.height - grid.bottom + 20)
  })

  it('follows the dark theme', () => {
    setChartTheme('dark')
    try {
      const option = buildOption(specOf('column', 'clustered', on()), money, env)
      expect(textAt(option, 'Q1')!.style!.fill).toBe(THEMES.dark.ink)
      expect(graphics(option).find((g) => g.type === 'line')!.style!.stroke).toBe(THEMES.dark.axis)
    } finally {
      setChartTheme('light')
    }
  })
})
