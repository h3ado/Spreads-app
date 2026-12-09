import { describe, expect, it } from 'vitest'
import { buildOption } from '../../src/charts/options'
import { boxData } from '../../src/charts/options/boxplot'
import { axis, emptyMessage, seriesOfType, specOf, tableOf } from './helpers'

const classic = [6, 7, 15, 36, 39, 40, 41, 42, 43, 47, 49]
const withOutlier = [1, 2, 3, 4, 5, 6, 7, 8, 9, 100, null]
const columns = tableOf([['Lab A', 'Lab B'], ...classic.map((value, i) => [value, withOutlier[i]])])

interface Box { value: Array<number | string> }

describe('box and whisker charts', () => {
  it('draws one box per series with exclusive quartiles by default', () => {
    const option = buildOption(specOf('boxplot'), columns)
    const boxes = seriesOfType(option, 'boxplot')
    expect(boxes).toHaveLength(1)
    const data = boxes[0].data as Box[]
    // [lower whisker, Q1, median, Q3, upper whisker]
    expect(data[0].value).toEqual([6, 15, 40, 43, 49])
    expect(data[1].value).toEqual([1, 2.75, 5.5, 8.25, 9])
    expect(axis(option, 'xAxis').data).toEqual(['Lab A', 'Lab B'])
    expect(axis(option, 'yAxis').scale).toBe(true)
  })

  it('switches to inclusive quartiles', () => {
    const option = buildOption(specOf('boxplot', 'default', { options: { quartiles: 'inclusive' } as never }), columns)
    const data = seriesOfType(option, 'boxplot')[0].data as Box[]
    expect(data[0].value).toEqual([6, 25.5, 40, 42.5, 49])
    expect(data[1].value).toEqual([1, 3.25, 5.5, 7.75, 9])
  })

  it('plots outliers as points over their box', () => {
    const option = buildOption(specOf('boxplot'), columns)
    const points = seriesOfType(option, 'scatter').filter((s) => s.name !== 'Mean')
    expect(points).toHaveLength(1)
    expect((points[0].data as Array<{ value: number[] }>).map((point) => point.value)).toEqual([[1, 100]])
  })

  it('extends the whiskers instead when outliers are off', () => {
    const option = buildOption(specOf('boxplot', 'default', { options: { outliers: false } as never }), columns)
    expect(seriesOfType(option, 'scatter').filter((s) => s.name !== 'Mean')).toHaveLength(0)
    expect((seriesOfType(option, 'boxplot')[0].data as Box[])[1].value[4]).toBe(100)
  })

  it('groups rows by a repeating category column', () => {
    const table = tableOf([
      ['Team', 'Score', 'Time'],
      ['Red', 1, 10], ['Red', 2, 20], ['Red', 3, 30], ['Red', 4, 40], ['Red', 5, 50],
      ['Blue', 10, 5], ['Blue', 20, 6], ['Blue', 30, 7],
    ])
    const data = boxData(specOf('boxplot'), table)
    expect(data.grouped).toBe(true)
    expect(data.labels).toEqual(['Red', 'Blue'])
    expect(data.groups.map((group) => group.name)).toEqual(['Score', 'Time'])
    expect(data.groups[0].boxes[0]).toMatchObject({ median: 3, n: 5 })
    expect(data.groups[1].boxes[1]).toMatchObject({ median: 6, n: 3 })
    const option = buildOption(specOf('boxplot'), table)
    expect(seriesOfType(option, 'boxplot').map((s) => s.name)).toEqual(['Score', 'Time'])
    expect((option.legend as { data: string[] }).data).toEqual(['Score', 'Time'])
  })

  it('shows a message without numbers', () => {
    expect(emptyMessage(buildOption(specOf('boxplot'), tableOf([['a'], ['b']])))).toMatch(/at least one column/)
  })
})

describe('box plot mean marker', () => {
  it('marks the mean of each box with an x, unless turned off', () => {
    const table = tableOf([['A', 'B'], [1, 10], [2, 20], [3, 30], [10, 40]])
    const option = buildOption(specOf('boxplot'), table)
    const mean = option.series.find((s) => s.name === 'Mean') as unknown as { data: Array<{ value: number[] }> }
    expect(mean.data.map((d) => d.value)).toEqual([[0, 4], [1, 25]])
    expect(buildOption(specOf('boxplot', 'default', { options: { meanMarker: false } as never }), table).series.some((s) => s.name === 'Mean')).toBe(false)
  })
})
