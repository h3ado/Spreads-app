import { describe, expect, it } from 'vitest'
import { reportChartSpec } from '../../src/risk/charts'
import { simulationReport, tornadoReport } from '../../src/risk/reports'
import { summarize } from '../../src/risk/stats'

describe('report charts', () => {
  it('draws the tornado as an overlapped clustered bar chart of changes from the base', () => {
    const report = tornadoReport({
      outputLabel: 'Price',
      base: 10,
      rows: [
        { label: 'a', base: 1, low: 0.9, high: 1.1, outputLow: 8, outputHigh: 13, swing: 5 },
        { label: 'b', base: 2, low: 1.8, high: 2.2, outputLow: 11, outputHigh: 9, swing: 2 },
      ],
    })
    const [tornado] = report.charts
    const spec = reportChartSpec(tornado, 'sheet', 'id')
    expect(spec).toMatchObject({ type: 'bar', subtype: 'clustered', headers: true, categories: true, orientation: 'columns' })
    expect(spec.options.overlap).toBe(100)
    // The chart's range is the label column and the two change columns, side by side.
    const values = report.grid.values()
    const { startRow, startColumn } = tornado.range
    expect(values[startRow].slice(startColumn, startColumn + 3)).toEqual(['Input', 'Input low', 'Input high'])
    expect(values[startRow + 1].slice(startColumn, startColumn + 3)).toEqual(['a', -2, 3])
    expect(values[startRow + 2].slice(startColumn, startColumn + 3)).toEqual(['b', 1, -1])
  })

  it('lays out the simulation summary with a histogram and an S-curve per output', () => {
    const values = Array.from({ length: 1000 }, (_, i) => i)
    const report = simulationReport({
      trials: 1000, completed: 1000, cancelled: false, seed: 1, seconds: 0.5,
      inputs: [{ label: 'x', distribution: { kind: 'uniform', min: 0, max: 1 } }],
      riskCells: [], correlations: [],
      outputs: [{ label: 'y', base: 500, threshold: 900, summary: summarize(values, 900) }],
    })
    const grid = report.grid.values()
    const row = (label: string) => grid.find((line) => line[0] === label)
    expect(row('Mean')?.[1]).toBe(499.5)
    expect(row('P50')?.[1]).toBe(499.5)
    expect(row('P(above threshold)')?.[1]).toBeCloseTo(0.099, 12)
    expect(report.charts.map((chart) => [chart.type, chart.subtype])).toEqual([['column', 'clustered'], ['scatter', 'lines']])
    const histogram = report.charts[0].range
    const frequencies = grid.slice(histogram.startRow + 1, histogram.endRow + 1).map((line) => line[3] as number)
    expect(frequencies.reduce((a, b) => a + b, 0)).toBeCloseTo(1, 12)
  })
})
