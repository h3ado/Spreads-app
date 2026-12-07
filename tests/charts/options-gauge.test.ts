import { describe, expect, it } from 'vitest'
import { buildOption } from '../../src/charts/options'
import { gaugeReading } from '../../src/charts/options/gauge'
import { emptyMessage, specOf, tableOf } from './helpers'

interface GaugeSeries { type: string; min: number; max: number; data: Array<{ value: number; name: string }>; detail: { formatter(value: number): string } }

describe('gauge', () => {
  it('reads the first number and names it from its label', () => {
    const table = tableOf([['Metric', 'Value'], ['Uptime', 73], ['Latency', 20], ['Errors', 5]])
    expect(gaugeReading(specOf('gauge'), table)).toEqual({ name: 'Uptime', value: 73, min: 0, max: 100 })
    const option = buildOption(specOf('gauge'), table)
    const gauge = option.series[0] as unknown as GaugeSeries
    expect(option.series).toHaveLength(1)
    expect(gauge).toMatchObject({ type: 'gauge', min: 0, max: 100 })
    expect(gauge.data).toEqual([{ value: 73, name: 'Uptime' }])
    expect((option.title as { text: string }).text).toBe('Uptime')
  })

  it('reads a lone cell', () => {
    expect(gaugeReading(specOf('gauge'), tableOf([[42]]))).toEqual({ name: '', value: 42, min: 0, max: 100 })
  })

  it('picks a round maximum above large values', () => {
    expect(gaugeReading(specOf('gauge'), tableOf([[730]]))?.max).toBe(1000)
    expect(gaugeReading(specOf('gauge'), tableOf([[1800]]))?.max).toBe(2000)
  })

  it('reads shares against 100%', () => {
    const table = tableOf([['Done'], [0.64]], {}, { 0: '0%' })
    expect(gaugeReading(specOf('gauge'), table)).toMatchObject({ value: 0.64, max: 1, name: 'Done' })
    const gauge = buildOption(specOf('gauge'), table).series[0] as unknown as GaugeSeries
    expect(gauge.detail.formatter(0.64)).toBe('64%')
  })

  it('uses the minimum and maximum from the options', () => {
    const spec = specOf('gauge', 'default', { options: { gaugeMin: -50, gaugeMax: 50 } as never })
    expect(gaugeReading(spec, tableOf([[10]]))).toMatchObject({ min: -50, max: 50 })
    // A maximum at or below the minimum is ignored.
    const bad = specOf('gauge', 'default', { options: { gaugeMin: 10, gaugeMax: 5 } as never })
    expect(gaugeReading(bad, tableOf([[40]]))?.max).toBe(100)
  })

  it('skips blanks to the first number', () => {
    expect(gaugeReading(specOf('gauge'), tableOf([['k', 'v'], ['a', null], ['b', 7]]))).toMatchObject({ name: 'b', value: 7 })
  })

  it('shows a message without a number', () => {
    expect(emptyMessage(buildOption(specOf('gauge'), tableOf([['a'], ['b']])))).toMatch(/number/)
  })
})
