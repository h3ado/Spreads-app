/**
 * Each ToolPak tool's output layout: Excel's labels in Excel's places, and the
 * numbers in them (reference values as in stats.test.ts: NIST certified or
 * computed offline with SciPy).
 */
import { describe, expect, it } from 'vitest'
import { parseComplex } from '../../src/analysis/stats/series'
import { ToolError } from '../../src/analysis/toolpak/grid'
import { runTool, TOOL_LIST } from '../../src/analysis/toolpak/tools'
import { LONGLEY, SIRSTV } from './data'

type Raw = Array<Array<number | string | boolean | null>>
const column = (label: string | null, values: number[]): Raw => [...(label === null ? [] : [[label]]), ...values.map((v) => [v])]
const columns = (labels: string[] | null, data: number[][]): Raw => {
  const rows = Math.max(...data.map((d) => d.length))
  const body = Array.from({ length: rows }, (_, i) => data.map((d) => d[i] ?? null))
  return labels ? [labels, ...body] : body
}
const near = (actual: unknown, expected: number, digits = 9) => {
  expect(typeof actual).toBe('number')
  expect(Math.abs((actual as number) - expected)).toBeLessThanOrEqual(10 ** -digits * Math.max(1, Math.abs(expected)))
}

describe('the tool list', () => {
  it('has the 19 tools of Excel\'s Data Analysis dialog, in its order', () => {
    expect(TOOL_LIST.map((tool) => tool.label)).toEqual([
      'Anova: Single Factor', 'Anova: Two-Factor With Replication', 'Anova: Two-Factor Without Replication', 'Correlation', 'Covariance',
      'Descriptive Statistics', 'Exponential Smoothing', 'F-Test Two-Sample for Variances', 'Fourier Analysis', 'Histogram', 'Moving Average',
      'Random Number Generation', 'Rank and Percentile', 'Regression', 'Sampling', 't-Test: Paired Two Sample for Means',
      't-Test: Two-Sample Assuming Equal Variances', 't-Test: Two-Sample Assuming Unequal Variances', 'z-Test: Two Sample for Means',
    ])
  })
})

describe('Descriptive Statistics', () => {
  const data = [3.2, 4.1, 4.1, 5.0, 6.7, 2.9, 8.8, 4.1, 5.5, 7.0, 3.3]
  it('lists the summary rows, kth values and the confidence level', () => {
    const grid = runTool('descriptive', { input: columns(['Sales', 'Ones'], [data, [1, 1, 1]]), labels: true, confidence: 95, kthLargest: 2, kthSmallest: 1 })
    const v = grid.values()
    expect(v.map((row) => row[0])).toEqual([
      'Sales', 'Mean', 'Standard Error', 'Median', 'Mode', 'Standard Deviation', 'Sample Variance', 'Kurtosis', 'Skewness', 'Range', 'Minimum',
      'Maximum', 'Sum', 'Count', 'Largest(2)', 'Smallest(1)', 'Confidence Level(95.0%)',
    ])
    near(v[1][1], 4.972727272727273, 13)
    near(v[2][1], 0.5603717774171179, 12)
    expect(v[4][1]).toBe(4.1)
    near(v[7][1], 0.11014461371208961, 12)
    near(v[8][1], 0.9241922552290359, 12)
    expect(v[13][1]).toBe(11)
    expect(v[14][1]).toBe(7)
    expect(v[15][1]).toBe(2.9)
    near(v[16][1], 1.2485861288077291, 10)
    // A constant column: no mode? It repeats, so mode is 1; kurtosis needs four values and spread.
    expect(v[0][2]).toBe('Ones')
    expect(v[4][3]).toBe(1)
    expect(v[7][3]).toBe('#DIV/0!')
    expect(grid.get(0, 0)?.style).toMatchObject({ italic: true, top: true, bottom: true })
  })
  it('names unlabelled columns Column1, Column2', () => {
    const v = runTool('descriptive', { input: columns(null, [[1, 2, 3], [4, 5, 7]]), summary: true }).values()
    expect([v[0][0], v[0][2]]).toEqual(['Column1', 'Column2'])
    expect(v[4][1]).toBe('#N/A')
  })
  it('refuses text the way Excel does', () => {
    expect(() => runTool('descriptive', { input: [[1], ['x']], summary: true })).toThrow(ToolError)
    expect(() => runTool('descriptive', { input: [[1], ['x']], summary: true })).toThrow('Input range contains non-numeric data.')
  })
})

describe('Regression', () => {
  it('writes Excel\'s summary output for Longley', () => {
    const inputX: Raw = [['GNP deflator', 'GNP', 'Unemployed', 'Armed Forces', 'Population', 'Year'], ...LONGLEY.y.map((_, i) => LONGLEY.x.map((c) => c[i]))]
    const grid = runTool('regression', { inputY: column('Employed', LONGLEY.y), inputX, labels: true, residuals: true, standardizedResiduals: true, normalProbabilityPlots: true })
    const v = grid.values()
    expect(v[0][0]).toBe('SUMMARY OUTPUT')
    expect(v.slice(2, 8).map((row) => row[0])).toEqual(['Regression Statistics', 'Multiple R', 'R Square', 'Adjusted R Square', 'Standard Error', 'Observations'])
    near(v[4][1], 0.995479004577296, 12)
    near(v[6][1], 304.854073561965, 9)
    expect(v[7][1]).toBe(16)
    expect(v[9][0]).toBe('ANOVA')
    expect(v[10]).toEqual([null, 'df', 'SS', 'MS', 'F', 'Significance F', null, null, null])
    expect(v[11].slice(0, 2)).toEqual(['Regression', 6])
    near(v[11][4], 330.285339234588, 9)
    expect(v.slice(12, 14).map((row) => row[0])).toEqual(['Residual', 'Total'])
    expect(v[15]).toEqual([null, 'Coefficients', 'Standard Error', 't Stat', 'P-value', 'Lower 95%', 'Upper 95%', 'Lower 95.0%', 'Upper 95.0%'])
    expect(v[16][0]).toBe('Intercept')
    expect(Math.abs((v[16][1] as number) + 3482258.63459582) / 3482258.63459582).toBeLessThan(1e-8)
    expect(v[17][0]).toBe('GNP deflator')
    expect(v[22][0]).toBe('Year')
    expect(Math.abs((v[22][1] as number) - 1829.15146461355) / 1829.15146461355).toBeLessThan(1e-8)
    expect(v[26][0]).toBe('RESIDUAL OUTPUT')
    expect(v[28].slice(0, 4)).toEqual(['Observation', 'Predicted Employed', 'Residuals', 'Standard Residuals'])
    expect(v[29][0]).toBe(1)
    expect(v[26][5]).toBe('PROBABILITY OUTPUT')
    expect(v[28].slice(5, 7)).toEqual(['Percentile', 'Employed'])
    near(v[29][5], 100 / 32, 13)
    expect(v[29][6]).toBe(60171)
    expect(grid.charts).toEqual([expect.objectContaining({ type: 'scatter', title: 'Normal Probability Plot' })])
  })
  it('constant is zero puts 0 and #N/A in the intercept row; plots add chart data', () => {
    const grid = runTool('regression', {
      inputY: column(null, [2.1, 3.9, 6.2, 7.8, 10.1]), inputX: column(null, [1, 2, 3, 4, 5]), constantZero: true, confidence: 90, lineFitPlots: true, residualPlots: true,
    })
    const v = grid.values()
    expect(v[16].slice(0, 4)).toEqual(['Intercept', 0, '#N/A', '#N/A'])
    expect(v[15][7]).toBe('Lower 90.0%')
    expect(v[17][0]).toBe('X Variable 1')
    expect(grid.charts.map((chart) => chart.title)).toEqual(['X Variable 1 Residual Plot', 'X Variable 1 Line Fit Plot'])
  })
})

describe('ANOVA tools', () => {
  it('Single Factor (SiRstv)', () => {
    const v = runTool('anova-single', { input: columns(null, SIRSTV), groupedBy: 'columns' }).values()
    expect(v[0][0]).toBe('Anova: Single Factor')
    expect(v[2][0]).toBe('SUMMARY')
    expect(v[3].slice(0, 5)).toEqual(['Groups', 'Count', 'Sum', 'Average', 'Variance'])
    expect(v[4].slice(0, 2)).toEqual(['Column 1', 5])
    expect(v[11][0]).toBe('ANOVA')
    expect(v[12]).toEqual(['Source of Variation', 'SS', 'df', 'MS', 'F', 'P-value', 'F crit'])
    expect(v[13][0]).toBe('Between Groups')
    near(v[13][4], 1.18046237440255, 10)
    expect(v[14][0]).toBe('Within Groups')
    expect(v[16][0]).toBe('Total')
    expect(v[16][2]).toBe(24)
  })
  it('Two-Factor With Replication', () => {
    const input: Raw = [
      [null, 'Low', 'High'],
      ['A', 4, 7], [null, 5, 8], [null, 6, 6],
      ['B', 5, 9], [null, 6, 7], [null, 8, 10],
      ['C', 3, 6], [null, 4, 5], [null, 4, 7],
    ]
    const v = runTool('anova-two-replication', { input, rowsPerSample: 3 }).values()
    expect(v[0][0]).toBe('Anova: Two-Factor With Replication')
    expect(v[2].slice(0, 4)).toEqual(['SUMMARY', 'Low', 'High', 'Total'])
    expect(v.slice(3, 8).map((row) => row[0])).toEqual(['A', 'Count', 'Sum', 'Average', 'Variance'])
    expect(v[4].slice(1, 4)).toEqual([3, 3, 6])
    expect(v[21][0]).toBe('Total')
    const anova = v.findIndex((row) => row[0] === 'ANOVA')
    expect(v.slice(anova + 2, anova + 8).map((row) => row[0])).toEqual(['Sample', 'Columns', 'Interaction', 'Within', null, 'Total'])
    near(v[anova + 2][4], 8.041666666666668, 10)
    near(v[anova + 4][5], 0.9593275995451185, 9)
  })
  it('Two-Factor Without Replication', () => {
    const v = runTool('anova-two', { input: columns(null, [[10, 11, 9, 14], [12, 15, 10, 16], [14, 13, 12, 15]]) }).values()
    expect(v[2]).toEqual(['SUMMARY', 'Count', 'Sum', 'Average', 'Variance', null, null])
    expect(v[3].slice(0, 3)).toEqual(['Row 1', 3, 36])
    expect(v[8].slice(0, 2)).toEqual(['Column 1', 4])
    const anova = v.findIndex((row) => row[0] === 'ANOVA')
    expect(v.slice(anova + 2, anova + 7).map((row) => row[0])).toEqual(['Rows', 'Columns', 'Error', null, 'Total'])
    near(v[anova + 2][4], 9.133333333333319, 10)
  })
})

describe('two-sample tests', () => {
  const a = [12.1, 14.3, 11.8, 15.2, 13.9, 12.7, 14.8, 13.1]
  const b = [11.4, 13.9, 12.2, 14.1, 12.8, 12.9, 13.6, 12.0]
  const c = [9.8, 11.2, 10.5, 12.9, 11.7, 10.1, 12.4, 11.0, 10.9, 13.3]
  it('paired t-test rows', () => {
    const v = runTool('t-test-paired', { input1: column('Before', a), input2: column('After', b), labels: true }).values()
    expect(v[0][0]).toBe('t-Test: Paired Two Sample for Means')
    expect(v[2]).toEqual([null, 'Before', 'After'])
    expect(v.slice(3).map((row) => row[0])).toEqual([
      'Mean', 'Variance', 'Observations', 'Pearson Correlation', 'Hypothesized Mean Difference', 'df', 't Stat', 'P(T<=t) one-tail',
      't Critical one-tail', 'P(T<=t) two-tail', 't Critical two-tail',
    ])
    near(v[9][1], 2.797583930775209, 12)
    expect(v[9][2]).toBeNull()
    expect(() => runTool('t-test-paired', { input1: column(null, a), input2: column(null, c) })).toThrow('Input ranges must have the same number of data points.')
  })
  it('unequal variances, z and F', () => {
    const t = runTool('t-test-unequal', { input1: column(null, a), input2: column(null, c) }).values()
    expect(t[2]).toEqual([null, 'Variable 1', 'Variable 2'])
    expect(t[7]).toEqual(['df', 15, null])
    const z = runTool('z-test', { input1: column(null, a), input2: column(null, c), variance1: 1.5, variance2: 1.2 }).values()
    expect(z.slice(3).map((row) => row[0])).toEqual([
      'Mean', 'Known Variance', 'Observations', 'Hypothesized Mean Difference', 'z', 'P(Z<=z) one-tail', 'z Critical one-tail', 'P(Z<=z) two-tail', 'z Critical two-tail',
    ])
    near(z[7][1], 3.8005375101232306, 12)
    const f = runTool('f-test', { input1: column(null, a), input2: column(null, c) }).values()
    expect(f.slice(3).map((row) => row[0])).toEqual(['Mean', 'Variance', 'Observations', 'df', 'F', 'P(F<=f) one-tail', 'F Critical one-tail'])
    expect(f[6].slice(1)).toEqual([7, 9])
  })
})

describe('other tools', () => {
  it('Correlation and Covariance: lower triangle with Column labels', () => {
    const data = [[1, 2, 3, 4, 5], [2, 3.5, 2.9, 5.1, 4.8], [3, 1, 0.5, 2, 1.5]]
    const corr = runTool('correlation', { input: columns(null, data) }).values()
    expect(corr[0]).toEqual([null, 'Column 1', 'Column 2', 'Column 3'])
    expect(corr[1]).toEqual(['Column 1', 1, null, null])
    near(corr[2][1], 0.8775269089525567, 13)
    near(corr[3][2], -0.1863416912547927, 13)
    const cov = runTool('covariance', { input: columns(null, data) }).values()
    near(cov[2][1], 1.44, 13)
    near(cov[3][3], 0.74, 13)
  })
  it('Histogram with bins, Pareto and cumulative percentage', () => {
    const grid = runTool('histogram', { input: column(null, [1, 2, 2, 3, 5, 7, 8, 11]), bins: column(null, [2, 5, 8]), pareto: true, cumulative: true, chart: true })
    const v = grid.values()
    expect(v[0]).toEqual(['Bin', 'Frequency', 'Cumulative %', 'Bin', 'Frequency', 'Cumulative %'])
    expect(v.slice(1).map((row) => row.slice(0, 2))).toEqual([[2, 3], [5, 2], [8, 2], ['More', 1]])
    expect(v[1].slice(3, 5)).toEqual([2, 3])
    expect(v[4][2]).toBe(1)
    expect(grid.get(1, 2)?.style?.format).toBe('0.00%')
    expect(grid.charts[0]).toMatchObject({ type: 'combo', title: 'Histogram', secondaryLine: 1 })
  })
  it('Rank and Percentile', () => {
    const v = runTool('rank-percentile', { input: column('Score', [7, 3, 9, 3, 5]), labels: true }).values()
    expect(v[0]).toEqual(['Point', 'Score', 'Rank', 'Percent'])
    expect(v.slice(1)).toEqual([[3, 9, 1, 1], [1, 7, 2, 0.75], [5, 5, 3, 0.5], [2, 3, 4, 0], [4, 3, 4, 0]])
  })
  it('Moving Average with standard errors and chart data', () => {
    const grid = runTool('moving-average', { input: column(null, [1, 2, 6, 4, 5, 9]), interval: 3, standardErrors: true, chart: true })
    const v = grid.values()
    expect(v.map((row) => row[0])).toEqual(['#N/A', '#N/A', 3, 4, 5, 6, null])
    expect(v[3][1]).toBe('#N/A')
    expect(typeof v[4][1]).toBe('number')
    expect(v[0].slice(3, 6)).toEqual(['Data Point', 'Actual', 'Forecast'])
    expect(grid.charts[0]).toMatchObject({ type: 'line', title: 'Moving Average' })
  })
  it('Exponential Smoothing', () => {
    const v = runTool('exponential-smoothing', { input: column(null, [10, 12, 11, 15]), damping: 0.3 }).values()
    expect(v.map((row) => row[0])).toEqual(['#N/A', 10, 0.7 * 12 + 0.3 * 10, 0.7 * 11 + 0.3 * (0.7 * 12 + 0.3 * 10)])
  })
  it('Sampling periodic and random', () => {
    expect(runTool('sampling', { input: column(null, [1, 2, 3, 4, 5, 6, 7]), method: 'periodic', period: 3 }).values()).toEqual([[3], [6]])
    const random = runTool('sampling', { input: column(null, [1, 2, 3]), method: 'random', count: 10, seed: 5 }).values().flat()
    expect(random).toHaveLength(10)
    expect(random.every((x) => [1, 2, 3].includes(x as number))).toBe(true)
  })
  it('Random Number Generation fills variables x count', () => {
    const v = runTool('random', { variables: 3, count: 4, distribution: { kind: 'uniform', from: 5, to: 6 }, seed: 1 }).values()
    expect(v).toHaveLength(4)
    expect(v.flat().every((x) => (x as number) >= 5 && (x as number) < 6)).toBe(true)
    expect(() => runTool('random', { count: 1, distribution: { kind: 'discrete', values: [1, 2], probabilities: [0.5, 0.4] } })).toThrow(/add up to 1/)
  })
  it('Fourier Analysis writes complex numbers as text, and refuses counts that are not powers of 2', () => {
    const v = runTool('fourier', { input: column(null, [1, 2, 3, 4, 0, -1, 2.5, 3]) }).values().flat()
    expect(v[0]).toBe(14.5)
    expect(v[2]).toBe('-4.5+6i')
    expect(v[4]).toBe(-1.5)
    const back = runTool('fourier', { input: v.map((x) => [x]), inverse: true }).values().flat()
    back.forEach((x, i) => expect(parseComplex(x as string | number)!.re).toBeCloseTo([1, 2, 3, 4, 0, -1, 2.5, 3][i], 12))
    expect(() => runTool('fourier', { input: column(null, [1, 2, 3]) })).toThrow(/2\^N/)
  })
})
