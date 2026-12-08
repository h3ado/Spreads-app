import { describe, expect, it } from 'vitest'
import { buildOption } from '../../src/charts/options'
import { PALETTES } from '../../src/charts/options/common'
import { MAX_SLICES, OTHER_COLOR, pieSlices } from '../../src/charts/options/pie'
import { emptyMessage, specOf, tableOf } from './helpers'

const browsers = tableOf([['Browser', 'Share'], ['Chrome', 64], ['Safari', 19], ['Edge', 5], ['Firefox', 3]])

interface PieSeries { radius: [string, string]; data: Array<{ name: string; value: number; itemStyle: { color: string } }> }

describe('pie and doughnut charts', () => {
  it('builds one slice per category from the first series', () => {
    const option = buildOption(specOf('pie', 'pie'), browsers)
    expect(option.series).toHaveLength(1)
    const pie = option.series[0] as unknown as PieSeries
    expect(option.series[0].type).toBe('pie')
    expect(pie.data.map((slice) => [slice.name, slice.value])).toEqual([['Chrome', 64], ['Safari', 19], ['Edge', 5], ['Firefox', 3]])
    expect(pie.data.map((slice) => slice.itemStyle.color)).toEqual(PALETTES.default.slice(0, 4))
    expect(pie.radius[0]).toBe('0%')
    expect((option.legend as { data: string[] }).data).toEqual(['Chrome', 'Safari', 'Edge', 'Firefox'])
    expect((option.title as { text: string }).text).toBe('Share')
  })

  it('cuts a hole sized by the option for doughnuts', () => {
    const half = buildOption(specOf('pie', 'doughnut', { options: { holeSize: 50 } as never }), browsers).series[0] as unknown as PieSeries
    expect(half.radius).toEqual(['38%', '76%'])
    const wide = buildOption(specOf('pie', 'doughnut', { options: { holeSize: 80 } as never }), browsers).series[0] as unknown as PieSeries
    expect(wide.radius).toEqual(['61%', '76%'])
  })

  it('leaves out zero, negative and blank values', () => {
    const table = tableOf([['k', 'v'], ['a', 5], ['b', 0], ['c', -2], ['d', null], ['e', 3]])
    expect(pieSlices(specOf('pie'), table).map((slice) => slice.name)).toEqual(['a', 'e'])
  })

  it('folds the smallest slices into Other beyond eight', () => {
    const rows = Array.from({ length: 12 }, (_, i) => [`Item ${i + 1}`, 12 - i])
    const slices = pieSlices(specOf('pie'), tableOf([['k', 'v'], ...rows]))
    expect(slices).toHaveLength(MAX_SLICES)
    expect(slices.slice(0, 7).map((slice) => slice.value)).toEqual([12, 11, 10, 9, 8, 7, 6])
    expect(slices[7]).toEqual({ name: 'Other', value: 5 + 4 + 3 + 2 + 1, color: OTHER_COLOR })
    expect(new Set(slices.map((slice) => slice.color)).size).toBe(MAX_SLICES)
  })

  it('shows a message when nothing can be a share', () => {
    expect(emptyMessage(buildOption(specOf('pie'), tableOf([['k', 'v'], ['a', -1], ['b', 0]])))).toMatch(/positive/)
  })
})
