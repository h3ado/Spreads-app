import { describe, expect, it } from 'vitest'
import { altNumber, applyChartAltText, chartAltText, withChartAltText } from '../../src/charts/alt-text'
import { altTextRule } from '../../src/a11y/rules/alt-text'
import { bridgeAltText } from '../../src/finance/variance/build'
import { simulationReport, tornadoReport } from '../../src/risk/reports'
import { summarize } from '../../src/risk/stats'

const chartDrawing = (data: Record<string, unknown>, extra: Record<string, unknown> = {}) => ({ componentKey: 'sheet-chart', data, ...extra }) as { componentKey: string; data: Record<string, unknown>; description?: string }

describe('alt text for charts the app builds (src/charts/alt-text.ts)', () => {
  it('moves data.altText onto the drawing description and out of the data', () => {
    const drawing = chartDrawing({ spec: { id: 'c' }, altText: '  Waterfall of profit.  ' })
    applyChartAltText({ drawings: [drawing] })
    expect(drawing.description).toBe('Waterfall of profit.')
    expect(drawing.data).toEqual({ spec: { id: 'c' } })
  })

  it('keeps a description that is already there, and leaves user charts and other drawings alone', () => {
    const own = chartDrawing({ spec: {}, altText: 'generated' }, { description: 'Written by the user' })
    const user = chartDrawing({ spec: {} })
    const slicer = { componentKey: 'sheet-data-slicer', data: { altText: 'x' } } as { componentKey: string; data: Record<string, unknown>; description?: string }
    applyChartAltText({ drawings: [own, user, slicer] })
    expect(own.description).toBe('Written by the user')
    expect(user.description).toBeUndefined()
    expect(slicer).toEqual({ componentKey: 'sheet-data-slicer', data: { altText: 'x' } })
  })

  it('gives the one chart inserted inside withChartAltText its text', async () => {
    const first = chartDrawing({ spec: {} })
    const second = chartDrawing({ spec: {} })
    await withChartAltText('Line chart of the forecast.', async () => {
      applyChartAltText({ drawings: [first] })
      applyChartAltText({ drawings: [second] })
    })
    const after = chartDrawing({ spec: {} })
    applyChartAltText({ drawings: [after] })
    expect(first.description).toBe('Line chart of the forecast.')
    expect(second.description).toBeUndefined()
    expect(after.description).toBeUndefined()
  })

  it('writes plain descriptions and numbers', () => {
    expect(chartAltText('bar', 'Tornado: Price')).toBe('Bar chart "Tornado: Price".')
    expect(chartAltText('line', '', 'the data in Sheet1!A1:B5.')).toBe('Line chart: the data in Sheet1!A1:B5.')
    expect(altNumber(1234.5)).toBe('1,234.5')
    expect(altNumber(0.1 + 0.2)).toBe('0.3')
    expect(altNumber(null)).toBe('')
    expect(altNumber(Number.NaN)).toBe('')
  })

  it('a chart with the generated description passes the checker', () => {
    const drawing = chartDrawing({ spec: { type: 'waterfall', title: 'Bridge' }, altText: 'Variance bridge.' }, { drawingId: 'd1', drawingType: 8 })
    const snapshot = (list: unknown[]) => ({
      sheetOrder: ['s1'],
      sheets: { s1: { name: 'Variance', cellData: {} } },
      resources: [{ name: 'SHEET_DRAWING_PLUGIN', data: JSON.stringify({ s1: { data: { d1: list[0] }, order: ['d1'] } }) }],
    }) as never
    expect(altTextRule(snapshot([drawing])).map((i) => i.objectId)).toEqual(['d1'])
    applyChartAltText({ drawings: [drawing] })
    expect(altTextRule(snapshot([drawing]))).toEqual([])
  })
})

describe('generated chart descriptions', () => {
  it('variance bridge: "from Budget 100 to Actual 115"', () => {
    const source = (header: string, values: Array<number | null>) => ({ header, values }) as never
    expect(bridgeAltText({ bridge: { topN: 5, totalLine: 1, totalLabel: 'Operating profit' }, sources: [source('Actual', [0, 115]), source('Budget', [0, 100])] }))
      .toBe('Variance bridge of Operating profit from Budget 100 to Actual 115 (waterfall chart): the 5 largest line effects in between, favourable ones rising and unfavourable ones falling, the rest as Other.')
    // No total line (sum of the drivers): no numbers.
    expect(bridgeAltText({ bridge: { topN: 3, totalLine: null, totalLabel: 'Profit (sum of the drivers)' }, sources: [source('Actual', []), source('Budget', [])] }))
      .toMatch(/^Variance bridge of Profit \(sum of the drivers\) from Budget to Actual \(waterfall chart\): the 3 largest/)
    expect(bridgeAltText({ bridge: null, sources: [] })).toBe('')
  })

  it('tornado, spider and Monte Carlo report charts carry alt text', () => {
    const tornado = tornadoReport({
      outputLabel: 'Price',
      base: 10,
      rows: [
        { label: 'a', base: 1, low: 0.9, high: 1.1, outputLow: 8, outputHigh: 13, swing: 5 },
        { label: 'b', base: 2, low: 1.8, high: 2.2, outputLow: 11, outputHigh: 9, swing: 2 },
      ],
      spider: { steps: [-0.1, 0, 0.1], inputs: ['a', 'b'], values: [[9, 10, 11], [10, 10, 10]] },
    })
    expect(tornado.charts.map((c) => c.altText)).toEqual([
      'Tornado chart of Price: for each of 2 inputs, the change in Price from the base value 10 with the input at its low and at its high, largest swing first.',
      'Spider chart of Price: one line per input (a, b) showing Price as that input changes by the same percentage, the others at their base values.',
    ])
    const values = Array.from({ length: 100 }, (_, i) => i)
    const simulation = simulationReport({
      trials: 100, completed: 100, cancelled: false, seed: 1, seconds: 0.1,
      inputs: [{ label: 'x', distribution: { kind: 'uniform', min: 0, max: 1 } }],
      riskCells: [], correlations: [],
      outputs: [{ label: 'NPV', base: 50, threshold: null, summary: summarize(values, null) }],
    })
    expect(simulation.charts.map((c) => c.altText)).toEqual([
      expect.stringMatching(/^Histogram of NPV over 100 Monte Carlo trials: the share of trials in each of \d+ ranges of value, from 0 to 99\.$/),
      'Cumulative distribution of NPV over 100 Monte Carlo trials: the probability of a value at or below each value of NPV.',
    ])
  })
})
