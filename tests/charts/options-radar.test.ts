import { describe, expect, it } from 'vitest'
import { buildOption } from '../../src/charts/options'
import { PALETTES } from '../../src/charts/options/common'
import { emptyMessage, specOf, tableOf } from './helpers'

const skills = tableOf([
  ['Skill', 'Ana', 'Ben'],
  ['Speed', 70, 55],
  ['Power', 62, 80],
  ['Stamina', 88, null],
  ['Agility', 91, 60],
  ['Tactics', 45, 73],
])

interface RadarItem { name: string; value: number[]; areaStyle?: unknown; lineStyle: { color: string } }

describe('radar charts', () => {
  it('makes a spoke per category on one shared scale and a ring per series', () => {
    const option = buildOption(specOf('radar', 'line'), skills)
    const radar = option.radar as { indicator: Array<{ name: string; max: number; min: number }> }
    expect(radar.indicator.map((spoke) => spoke.name)).toEqual(['Speed', 'Power', 'Stamina', 'Agility', 'Tactics'])
    // 91 rounds up to a clean 100 on every spoke.
    expect(radar.indicator.every((spoke) => spoke.max === 100 && spoke.min === 0)).toBe(true)
    expect(option.series).toHaveLength(1)
    expect(option.series[0].type).toBe('radar')
    const items = option.series[0].data as RadarItem[]
    expect(items.map((item) => item.name)).toEqual(['Ana', 'Ben'])
    expect(items[0].value).toEqual([70, 62, 88, 91, 45])
    // A missing value sits on the inner ring instead of breaking the outline.
    expect(items[1].value).toEqual([55, 80, 0, 60, 73])
    expect(items.map((item) => item.lineStyle.color)).toEqual(PALETTES.default.slice(0, 2))
    expect(items[0].areaStyle).toBeUndefined()
    expect((option.legend as { data: string[] }).data).toEqual(['Ana', 'Ben'])
  })

  it('fills the rings in the filled variant', () => {
    const items = buildOption(specOf('radar', 'filled'), skills).series[0].data as RadarItem[]
    expect(items.every((item) => item.areaStyle !== undefined)).toBe(true)
  })

  it('takes scale bounds from the value axis settings', () => {
    const spec = specOf('radar')
    spec.axes.y = { ...spec.axes.y, min: 20, max: 120 }
    const radar = buildOption(spec, skills).radar as { indicator: Array<{ max: number; min: number }> }
    expect(radar.indicator[0]).toMatchObject({ min: 20, max: 120 })
  })

  it('needs at least three categories', () => {
    expect(emptyMessage(buildOption(specOf('radar'), tableOf([['k', 'v'], ['a', 1], ['b', 2]])))).toMatch(/three categories/)
  })
})
