import { describe, expect, it } from 'vitest'
import { buildOption } from '../../src/charts/options'
import { toPercentages } from '../../src/charts/options/cartesian'
import { LARGE_THRESHOLD, PALETTES, paletteColor, shouldSlant } from '../../src/charts/options/common'
import { axis, emptyMessage, REGIONS, specOf, tableOf } from './helpers'

const table = tableOf(REGIONS)

describe('column and bar charts', () => {
  it('builds one bar series per column on a category axis', () => {
    const option = buildOption(specOf('column', 'clustered'), table)
    expect(option.series.map((s) => s.type)).toEqual(['bar', 'bar', 'bar'])
    expect(option.series.map((s) => s.name)).toEqual(['Q1', 'Q2', 'Q3'])
    expect(option.series[0].data).toEqual([12000, 9000, 14000, 7000])
    expect(option.series.every((s) => s.stack === undefined)).toBe(true)
    expect(axis(option, 'xAxis')).toMatchObject({ type: 'category', data: ['North', 'South', 'East', 'West'] })
    expect(axis(option, 'yAxis').type).toBe('value')
    expect((option.legend as { data: string[] }).data).toEqual(['Q1', 'Q2', 'Q3'])
  })

  it('assigns palette slots in order', () => {
    const option = buildOption(specOf('column'), table)
    expect(option.series.map((s) => (s.itemStyle as { color: string }).color)).toEqual(PALETTES.default.slice(0, 3))
  })

  it('stacks every series in one group', () => {
    const option = buildOption(specOf('column', 'stacked'), table)
    expect(option.series.map((s) => s.stack)).toEqual(['total', 'total', 'total'])
    expect(option.series[1].data).toEqual([15000, 11000, 13500, 9500])
    expect(axis(option, 'yAxis').max).toBeUndefined()
  })

  it('converts 100% stacked values to shares on a 0–100 axis', () => {
    const option = buildOption(specOf('column', 'percent'), table)
    const first = option.series.map((s) => (s.data as number[])[0])
    expect(first[0]).toBeCloseTo((12000 / 44500) * 100, 10)
    expect(first.reduce((a, b) => a + b, 0)).toBeCloseTo(100, 10)
    expect(axis(option, 'yAxis')).toMatchObject({ min: 0, max: 100 })
    expect(axis(option, 'yAxis').axisLabel.formatter?.(50)).toBe('50%')
  })

  it('swaps the axes for horizontal bars and lists categories top to bottom', () => {
    const option = buildOption(specOf('bar', 'stacked'), table)
    expect(axis(option, 'xAxis').type).toBe('value')
    expect(axis(option, 'yAxis')).toMatchObject({ type: 'category', inverse: true, data: ['North', 'South', 'East', 'West'] })
    expect(option.series.map((s) => s.stack)).toEqual(['total', 'total', 'total'])
  })

  it('titles a single-series chart with its header and hides the legend', () => {
    const single = tableOf([['Month', 'Revenue'], ['Jan', 5], ['Feb', 7], ['Mar', 6]])
    const option = buildOption(specOf('column'), single)
    expect((option.title as { text: string }).text).toBe('Revenue')
    expect(option.legend).toBeUndefined()
    expect(buildOption(specOf('column', undefined, { title: '' }), single).title).toBeUndefined()
    expect((buildOption(specOf('column', undefined, { title: 'Mine' }), single).title as { text: string }).text).toBe('Mine')
  })

  it('writes large value ticks compactly and small ones in full', () => {
    const option = buildOption(specOf('column'), table)
    expect(axis(option, 'yAxis').axisLabel.formatter?.(15000)).toBe('15K')
    const small = buildOption(specOf('column'), tableOf([['k', 'v'], ['a', 1500], ['b', 900]]))
    expect(axis(small, 'yAxis').axisLabel.formatter?.(1500)).toBe('1,500')
  })

  it('applies axis settings, renames, colours and hidden series', () => {
    const spec = specOf('column', 'clustered', {
      series: { 0: { name: 'First', color: '#101010' }, 1: { hidden: true } },
      legend: { show: true, position: 'right' },
    })
    spec.axes.y = { ...spec.axes.y, title: 'Units', min: 0, max: 20000, log: true, format: '#,##0', gridlines: false }
    spec.axes.x = { ...spec.axes.x, title: 'Region' }
    const option = buildOption(spec, table)
    expect(option.series.map((s) => s.name)).toEqual(['First', 'Q3'])
    expect((option.series[0].itemStyle as { color: string }).color).toBe('#101010')
    // Colour follows the series, not its position: Q3 keeps slot 3 when Q2 is hidden.
    expect((option.series[1].itemStyle as { color: string }).color).toBe(PALETTES.default[2])
    expect(axis(option, 'yAxis')).toMatchObject({ type: 'log', name: 'Units', min: 0, max: 20000 })
    expect(axis(option, 'yAxis').splitLine.show).toBe(false)
    expect(axis(option, 'yAxis').axisLabel.formatter?.(15000)).toBe('15,000')
    expect(axis(option, 'xAxis').name).toBe('Region')
    expect(option.legend).toMatchObject({ orient: 'vertical', right: 12 })
  })

  it('shows a message instead of a chart when there are no numbers', () => {
    expect(emptyMessage(buildOption(specOf('column'), tableOf([['a', 'b'], ['c', 'd']])))).toMatch(/numbers/)
  })
})

describe('line and area charts', () => {
  it('builds plain lines that fit the data rather than starting at zero', () => {
    const option = buildOption(specOf('line', 'plain'), table)
    expect(option.series.map((s) => s.type)).toEqual(['line', 'line', 'line'])
    expect(option.series[0]).toMatchObject({ showSymbol: false, smooth: false, connectNulls: false })
    expect(option.series[0].areaStyle).toBeUndefined()
    expect(axis(option, 'yAxis').scale).toBe(true)
  })

  it('supports markers, smooth, stacked and step variants', () => {
    expect(buildOption(specOf('line', 'markers'), table).series[0]).toMatchObject({ showSymbol: true, symbolSize: 8 })
    expect(buildOption(specOf('line', 'smooth'), table).series[0].smooth).toBeGreaterThan(0)
    expect(buildOption(specOf('line', 'step'), table).series[0].step).toBe('end')
    const stacked = buildOption(specOf('line', 'stacked'), table)
    expect(stacked.series.map((s) => s.stack)).toEqual(['total', 'total', 'total'])
    expect(axis(stacked, 'yAxis').scale).toBe(false)
  })

  it('keeps gaps for blanks and errors', () => {
    const gappy = tableOf([['k', 'v'], ['a', 1], ['b', null], ['c', '#N/A'], ['d', 4]])
    expect(buildOption(specOf('line'), gappy).series[0].data).toEqual([1, null, null, 4])
  })

  it('fills areas, stacking and normalising when asked', () => {
    const plain = buildOption(specOf('area', 'plain'), table)
    expect(plain.series[0].type).toBe('line')
    expect(plain.series[0].areaStyle).toBeDefined()
    expect(plain.series[0].stack).toBeUndefined()
    expect(buildOption(specOf('area', 'stacked'), table).series.map((s) => s.stack)).toEqual(['total', 'total', 'total'])
    const percent = buildOption(specOf('area', 'percent'), table)
    expect(axis(percent, 'yAxis')).toMatchObject({ min: 0, max: 100 })
    expect((percent.series[2].data as number[])[3]).toBeCloseTo((12000 / 28500) * 100, 10)
  })

  it('switches to sampled rendering without animation for large data', () => {
    const rows = Array.from({ length: LARGE_THRESHOLD + 1 }, (_, i) => [i, Math.sin(i / 50)])
    const option = buildOption(specOf('line'), tableOf([['x', 'y'], ...rows], { categories: true }))
    expect(option.animation).toBe(false)
    expect(option.series[0]).toMatchObject({ sampling: 'lttb', showSymbol: false })
    expect((option.series[0].data as number[]).length).toBe(LARGE_THRESHOLD + 1)
    expect(buildOption(specOf('line'), table).animation).toBe(true)
  })
})

describe('combo charts', () => {
  it('draws the last series as a line and the rest as columns by default', () => {
    const option = buildOption(specOf('combo'), table)
    expect(option.series.map((s) => s.type)).toEqual(['bar', 'bar', 'line'])
    expect(Array.isArray(option.yAxis)).toBe(false)
  })

  it('honours per-series type, stack group and secondary axis', () => {
    const spec = specOf('combo', 'default', {
      series: { 0: { kind: 'area' }, 1: { kind: 'column', stack: 'a' }, 2: { kind: 'column', stack: 'a', secondary: true } },
    })
    const option = buildOption(spec, table)
    expect(option.series.map((s) => s.type)).toEqual(['line', 'bar', 'bar'])
    expect(option.series[0].areaStyle).toBeDefined()
    expect(option.series.map((s) => s.stack)).toEqual([undefined, 'a', 'a'])
    expect(option.series.map((s) => s.yAxisIndex)).toEqual([undefined, undefined, 1])
    expect(option.yAxis).toHaveLength(2)
    expect(axis(option, 'yAxis', 1)).toMatchObject({ position: 'right' })
    expect(axis(option, 'yAxis', 1).splitLine.show).toBe(false)
  })
})

describe('category labels', () => {
  const wordy = tableOf([['Step', 'Amount'], ['Opening balance', 1], ['Product sales', 2], ['Professional services', 3], ['Salaries and wages', 4], ['Office rent', 5], ['Marketing', 6], ['Closing balance', 7]])

  it('slants long names so none is dropped', () => {
    const label = (axis(buildOption(specOf('column'), wordy), 'xAxis').axisLabel as unknown as { rotate: number; interval: number | string })
    expect(label.rotate).toBeGreaterThan(0)
    expect(label.interval).toBe(0)
  })

  it('keeps short names level', () => {
    const label = (axis(buildOption(specOf('column'), table), 'xAxis').axisLabel as unknown as { rotate: number; interval: number | string })
    expect(label.rotate).toBe(0)
    expect(label.interval).toBe('auto')
  })

  it('thins dates instead of slanting them', () => {
    const rows = Array.from({ length: 24 }, (_, i) => [45000 + i * 30, i])
    const dated = tableOf([['Month', 'Value'], ...rows], {}, { 0: 'mmmm yyyy' })
    const spec = specOf('line')
    spec.axes.x = { ...spec.axes.x, kind: 'text' }
    const label = (axis(buildOption(spec, dated), 'xAxis').axisLabel as unknown as { rotate: number; interval: number | string })
    expect(label.rotate).toBe(0)
    expect(label.interval).toBe('auto')
    // By default dates get a time scale, which never slants.
    expect(axis(buildOption(specOf('line'), dated), 'xAxis').type).toBe('time')
  })

  it('decides slanting from the room each label has', () => {
    expect(shouldSlant(['Jan', 'Feb', 'Mar'], 300)).toBe(false)
    expect(shouldSlant(['A rather long label', 'Another long label', 'Third'], 200)).toBe(true)
    // Too many categories to show every label even slanted: leave it to thinning.
    expect(shouldSlant(Array.from({ length: 50 }, (_, i) => `Category number ${i}`), 300)).toBe(false)
    expect(shouldSlant(['Only one long label here'], 40)).toBe(false)
    expect(shouldSlant(['Long label', 'Another one'], undefined)).toBe(false)
  })
})

describe('helpers', () => {
  it('computes shares of the absolute total and leaves empty categories as gaps', () => {
    const shares = toPercentages([{ values: [1, 0, null] }, { values: [3, 0, 4] }], 3)
    expect(shares).toEqual([[25, null, null], [75, null, 100]])
  })

  it('never reuses a colour unchanged past the eighth series', () => {
    const colors = Array.from({ length: 24 }, (_, i) => paletteColor('default', i))
    expect(new Set(colors).size).toBe(24)
    expect(colors.slice(0, 8)).toEqual([...PALETTES.default])
  })

  it('keeps the same eight hues in every palette', () => {
    const hues = [...PALETTES.default].sort()
    for (const palette of Object.values(PALETTES)) expect([...palette].sort()).toEqual(hues)
  })
})
