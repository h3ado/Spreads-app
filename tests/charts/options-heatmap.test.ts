import { describe, expect, it } from 'vitest'
import { buildOption } from '../../src/charts/options'
import { SEQUENTIAL } from '../../src/charts/options/common'
import { DIVERGING, heatmapCells } from '../../src/charts/options/heatmap'
import { axis, emptyMessage, specOf, tableOf } from './helpers'

const traffic = tableOf([
  ['Hour', 'Mon', 'Tue', 'Wed'],
  ['09:00', 12, 18, 9],
  ['12:00', 40, null, 33],
  ['15:00', 27, 31, 22],
  ['18:00', 5, 8, 60],
])

interface VisualMap { min: number; max: number; show: boolean; inRange: { color: string[] } }

describe('heatmap', () => {
  it('lays the matrix out as it is in the sheet: columns across, rows down', () => {
    const option = buildOption(specOf('heatmap'), traffic)
    expect(option.series).toHaveLength(1)
    expect(option.series[0].type).toBe('heatmap')
    expect(axis(option, 'xAxis')).toMatchObject({ type: 'category', data: ['Mon', 'Tue', 'Wed'], position: 'top' })
    expect(axis(option, 'yAxis')).toMatchObject({ type: 'category', data: ['09:00', '12:00', '15:00', '18:00'], inverse: true })
  })

  it('emits [column, row, value] for every numeric cell and skips blanks', () => {
    const cells = heatmapCells(specOf('heatmap'), traffic)
    expect(cells.cells).toHaveLength(11)
    expect(cells.cells).toContainEqual([0, 0, 12])
    expect(cells.cells).toContainEqual([2, 3, 60])
    expect(cells.cells.some(([x, y]) => x === 1 && y === 1)).toBe(false)
    expect([cells.min, cells.max]).toEqual([5, 60])
  })

  it('maps values onto one hue from light to dark', () => {
    const map = buildOption(specOf('heatmap'), traffic).visualMap as VisualMap
    expect(map).toMatchObject({ min: 5, max: 60, show: true })
    expect(map.inRange.color.every((color) => SEQUENTIAL.includes(color))).toBe(true)
    const steps = map.inRange.color.map((color) => SEQUENTIAL.indexOf(color))
    expect([...steps].sort((a, b) => a - b)).toEqual(steps)
  })

  it('uses a symmetric two-hue scale with a neutral middle across zero', () => {
    const changes = tableOf([['k', 'a', 'b'], ['x', -8, 3], ['y', 2, -1], ['z', 4, 0]])
    const map = buildOption(specOf('heatmap'), changes).visualMap as VisualMap
    expect(map).toMatchObject({ min: -8, max: 8 })
    expect(map.inRange.color).toEqual(DIVERGING)
    expect(DIVERGING[2]).toBe('#efefef')
  })

  it('hides the colour scale with the legend and labels cells on request', () => {
    const hidden = buildOption(specOf('heatmap', 'default', { legend: { show: false, position: 'bottom' } }), traffic)
    expect((hidden.visualMap as VisualMap).show).toBe(false)
    const labelled = buildOption(specOf('heatmap', 'default', { dataLabels: true }), traffic)
    const first = (labelled.series[0].data as Array<{ value: number[]; label: { color: string } }>)[0]
    expect(first.value).toEqual([0, 0, 12])
    expect(first.label.color).toMatch(/^#(0b0b0b|ffffff)$/)
  })

  it('shows a message without numbers', () => {
    expect(emptyMessage(buildOption(specOf('heatmap'), tableOf([['a', 'b'], ['c', 'd']])))).toMatch(/block of numbers/)
  })
})
