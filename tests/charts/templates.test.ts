import { describe, expect, it } from 'vitest'
import { createSpec, defaultErrorBars, defaultTrendline } from '../../src/charts/model'
import {
  addTemplate, applyTemplate, loadTemplates, readTemplates, removeTemplate, templatesToJson, toTemplate, type TemplateStorage,
} from '../../src/charts/templates'

function memory(): TemplateStorage {
  const items = new Map<string, string>()
  return { getItem: (k) => items.get(k) ?? null, setItem: (k, v) => void items.set(k, v) }
}

const styled = {
  ...createSpec({ id: 'c1', type: 'line', source: { sheetId: 's1', range: { startRow: 0, endRow: 9, startColumn: 0, endColumn: 2 } } }),
  subtype: 'markers',
  title: 'Revenue',
  titleRef: '=Sheet1!A1',
  palette: 'violet' as const,
  extraRanges: [{ startRow: 0, endRow: 9, startColumn: 5, endColumn: 5 }],
  chartArea: { fill: '#fafafa', border: '#cccccc' },
  series: {
    0: { color: '#123456', name: 'Mine', trendline: defaultTrendline('exponential'), points: { 2: { color: '#ff0000' } } },
    1: { errorBars: { y: { ...defaultErrorBars('custom'), plus: 'S!A1:A9' }, x: defaultErrorBars('fixed') }, hidden: true },
  },
}

describe('chart templates', () => {
  it('keeps the formatting and drops what belongs to the workbook', () => {
    const template = toTemplate(styled, '  Board ', 1)
    expect(template.name).toBe('Board')
    expect(template.spec).not.toHaveProperty('source')
    expect(template.spec).not.toHaveProperty('id')
    expect(template.spec).not.toHaveProperty('extraRanges')
    expect(template.spec.titleRef).toBeNull()
    expect(template.spec.series[0]).toEqual({ color: '#123456', trendline: defaultTrendline('exponential') })
    expect(template.spec.series[1]).toEqual({ errorBars: { x: defaultErrorBars('fixed') } })
  })

  it('applies a template to another chart, keeping that chart’s data', () => {
    const other = createSpec({ id: 'c2', type: 'column', source: { sheetId: 's2', range: { startRow: 3, endRow: 8, startColumn: 1, endColumn: 4 } }, title: 'Costs' })
    const next = applyTemplate(other, toTemplate(styled, 'Board'))
    expect(next).toMatchObject({ id: 'c2', type: 'line', subtype: 'markers', palette: 'violet', title: 'Revenue', source: other.source, chartArea: { fill: '#fafafa' } })
    expect(next.series[0].color).toBe('#123456')
  })

  it('stores templates, replaces by name, and moves them through JSON', () => {
    const store = memory()
    addTemplate(toTemplate(styled, 'A'), store)
    addTemplate(toTemplate(styled, 'B'), store)
    expect(addTemplate(toTemplate({ ...styled, palette: 'forest' }, 'A'), store).map((t) => t.name)).toEqual(['B', 'A'])
    expect(loadTemplates(store).find((t) => t.name === 'A')?.spec.palette).toBe('forest')
    const json = templatesToJson(loadTemplates(store))
    expect(readTemplates(JSON.parse(json)).map((t) => t.name)).toEqual(['B', 'A'])
    expect(readTemplates({ templates: [{ name: 'bad', spec: { type: 'nope' } }, 'x'] })).toEqual([])
    expect(removeTemplate('B', store).map((t) => t.name)).toEqual(['A'])
  })
})
