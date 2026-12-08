import { describe, expect, it } from 'vitest'
import { buildOption } from '../../src/charts/options'
import { SEQUENTIAL } from '../../src/charts/options/common'
import { funnelColors, funnelStages, labelsFit } from '../../src/charts/options/funnel'
import { emptyMessage, specOf, tableOf } from './helpers'

const pipeline = tableOf([['Stage', 'Deals'], ['Qualified', 420], ['Leads', 1200], ['Won', 60], ['Proposal', 180], ['Lost', 0]])

interface Stage { name: string; value: number; itemStyle: { color: string }; label: { color: string; position: string } }

describe('funnel charts', () => {
  it('orders stages from widest to narrowest and drops empty ones', () => {
    const option = buildOption(specOf('funnel'), pipeline)
    expect(option.series).toHaveLength(1)
    expect(option.series[0]).toMatchObject({ type: 'funnel', sort: 'descending' })
    const stages = option.series[0].data as Stage[]
    expect(stages.map((stage) => [stage.name, stage.value])).toEqual([['Leads', 1200], ['Qualified', 420], ['Proposal', 180], ['Won', 60]])
  })

  it('steps one hue from dark to light, with label ink that reads on each step', () => {
    const stages = buildOption(specOf('funnel'), pipeline).series[0].data as Stage[]
    const indexes = stages.map((stage) => SEQUENTIAL.indexOf(stage.itemStyle.color))
    expect(indexes.every((index) => index >= 0)).toBe(true)
    expect([...indexes].sort((a, b) => b - a)).toEqual(indexes)
    expect(new Set(indexes).size).toBe(stages.length)
    // White ink on the dark top stage.
    expect(stages[0].label).toEqual({ position: 'inside', color: '#ffffff' })
  })

  it('writes a label beside its stage when it would not fit inside', () => {
    const stages = funnelStages(specOf('funnel'), pipeline)
    expect(stages.map((stage) => stage.text)).toEqual(['Leads  1,200', 'Qualified  420', 'Proposal  180', 'Won  60'])
    // 300px wide at the top: the top stage holds its label, the narrow tail does not.
    expect(labelsFit(stages, 300)).toEqual([true, false, false, false])
    expect(labelsFit(stages, 3000)).toEqual([true, true, true, true])
    const narrow = buildOption(specOf('funnel'), pipeline, { width: 300, height: 240 }).series[0].data as Stage[]
    const last = narrow[narrow.length - 1].label
    // Beside the funnel the label wears ordinary text ink, not the ink chosen for a fill.
    expect(last).toEqual({ position: 'right', color: '#191919' })
  })

  it('never uses the faintest steps of the ramp', () => {
    for (const count of [1, 2, 5, 9]) {
      for (const color of funnelColors(count)) expect(SEQUENTIAL.indexOf(color)).toBeGreaterThanOrEqual(3)
    }
  })

  it('has no legend unless asked: the stages are labelled directly', () => {
    expect(buildOption(specOf('funnel'), pipeline).legend).toBeUndefined()
    const shown = buildOption(specOf('funnel', 'default', { legend: { show: true, position: 'bottom' } }), pipeline)
    expect((shown.legend as { data: string[] }).data).toEqual(['Leads', 'Qualified', 'Proposal', 'Won'])
  })

  it('shows a message without positive numbers', () => {
    expect(emptyMessage(buildOption(specOf('funnel'), tableOf([['k', 'v'], ['a', 0], ['b', -1]])))).toMatch(/positive/)
  })
})
