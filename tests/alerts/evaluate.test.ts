import { describe, expect, it } from 'vitest'
import { type AlertValue, type RuleState, step, valueText } from '../../src/alerts/evaluate'
import type { AlertCondition } from '../../src/alerts/model'
import { cleanText, readRule } from '../../src/alerts/model'
import { notificationText } from '../../src/alerts/notify'
import { parseTargetText, splitSheetRef } from '../../src/alerts/target'

/** Feeds values one by one; returns which ones fired. */
function run(condition: AlertCondition, values: AlertValue[], options: { cooldownMinutes?: number; times?: number[] } = {}): AlertValue[] {
  let state: RuleState | undefined
  const fired: AlertValue[] = []
  values.forEach((value, i) => {
    const result = step({ condition, cooldownMinutes: options.cooldownMinutes }, state, value, options.times?.[i] ?? i * 1000)
    state = result.state
    if (result.fire) fired.push(value)
  })
  return fired
}

describe('edge-triggered alerts', () => {
  it('goes above: fires when it crosses, not while it stays above, again after dropping', () => {
    expect(run({ kind: 'above', threshold: 100 }, [null, 150, 160, 50, 120, 100, 101])).toEqual([150, 120, 101])
  })

  it('goes below', () => {
    expect(run({ kind: 'below', threshold: 0 }, [10, -1, -5, 3, -2])).toEqual([-1, -2])
  })

  it('the first value is a baseline: a condition already true does not fire', () => {
    expect(run({ kind: 'above', threshold: 100 }, [500, 600])).toEqual([])
    expect(run({ kind: 'above', threshold: 100 }, [500, 50, 600])).toEqual([600])
  })

  it('text and errors are not numbers', () => {
    expect(run({ kind: 'above', threshold: 1 }, [0, '200', { error: '#N/A' }, true, 2])).toEqual([2])
  })

  it('becomes FALSE / TRUE', () => {
    expect(run({ kind: 'becomes', value: false }, [true, false, false, true, false])).toEqual([false, false])
    expect(run({ kind: 'becomes', value: true }, [null, true, 1, true])).toEqual([true, true])
  })

  it('changes: every change of value, not repeats', () => {
    expect(run({ kind: 'changes' }, [1, 1, 2, 2, 'x', { error: '#DIV/0!' }, { error: '#DIV/0!' }, null])).toEqual([2, 'x', { error: '#DIV/0!' }, null])
  })

  it('is an error: when it turns into one, once', () => {
    expect(run({ kind: 'error' }, [1, { error: '#REF!' }, { error: '#N/A' }, 2, { error: '#N/A' }])).toEqual([{ error: '#REF!' }, { error: '#N/A' }])
  })

  it('cooldown keeps a rule quiet and uses up the edge', () => {
    const min = 60_000
    // Crosses at t=1m, again at 3m (inside a 5 minute cooldown), again at 10m.
    const values = [0, 150, 50, 150, 160, 50, 150]
    const times = [0, 1, 2, 3, 6, 9, 10].map((m) => m * min)
    expect(run({ kind: 'above', threshold: 100 }, values, { cooldownMinutes: 5, times })).toEqual([150, 150])
    const fired = run({ kind: 'above', threshold: 100 }, values, { cooldownMinutes: 5, times })
    expect(fired.length).toBe(2)
    // The suppressed crossing at 3m did not fire at 6m while the value stayed above.
    expect(run({ kind: 'changes' }, [1, 2, 3, 4], { cooldownMinutes: 1, times: [0, 10_000, 20_000, 70_000] })).toEqual([2, 4])
  })

  it('values as text', () => {
    expect([null, true, 3.5, 'a', { error: '#N/A' }].map((v) => valueText(v as AlertValue))).toEqual(['(blank)', 'TRUE', '3.5', 'a', '#N/A'])
  })
})

describe('alert rules and their text', () => {
  it('reads only valid rules; names and messages become plain one-line text', () => {
    expect(readRule({ name: 'x', target: { kind: 'cell', sheetId: 's1', row: 0, column: 0 }, condition: { kind: 'above', threshold: 1 } }, 'r1')).toMatchObject({ id: 'r1' })
    expect(readRule({ target: { kind: 'cell', sheetId: 's1', row: -1, column: 0 }, condition: { kind: 'changes' } }, 'r')).toBeNull()
    expect(readRule({ target: { kind: 'name', name: 'Bad name!' }, condition: { kind: 'changes' } }, 'r')).toBeNull()
    expect(readRule({ target: { kind: 'name', name: 'Cash' }, condition: { kind: 'above', threshold: 'x' } }, 'r')).toBeNull()
    expect(readRule({ target: { kind: 'check', checkId: 'c' }, condition: { kind: 'changes' } }, 'bad id')).toBeNull()
    const rule = readRule({ name: '<b>Cash</b>\n‮evil', message: 'line1\r\nline2'.repeat(100), cooldownMinutes: 1e9, target: { kind: 'name', name: 'Cash' }, condition: { kind: 'below', threshold: 0 } }, 'r')!
    expect(rule.name).toBe('<b>Cash</b> evil')
    expect(rule.message!.includes('\n')).toBe(false)
    expect([...rule.message!].length).toBe(300)
    expect(rule.cooldownMinutes).toBe(7 * 24 * 60)
    expect(cleanText('a'.repeat(200), 80).length).toBe(80)
  })

  it('a notification says only the rule name, the address and the displayed value, capped at 100 characters', () => {
    const text = notificationText('Cash low\nsecond line', "'Q1 Plan'!B5", 'x'.repeat(500))
    expect(text.title).toBe('Spreadsheet alert')
    expect(text.body.startsWith("Cash low second line: 'Q1 Plan'!B5 = ")).toBe(true)
    const value = text.body.split(' = ')[1]
    expect([...value].length).toBe(100)
    expect(value.endsWith('…')).toBe(true)
    expect(notificationText('n'.repeat(500), 'A1', '1').body.length).toBeLessThan(100)
    expect(notificationText('', 'A1', '‮1').body).toBe('Alert: A1 = 1')
  })

  it('parses targets typed in the dialog', () => {
    expect(parseTargetText('A1')).toEqual({ kind: 'cell', sheet: null, row: 0, column: 0 })
    expect(parseTargetText("'Q1 Plan'!$C$3:D9")).toEqual({ kind: 'cell', sheet: 'Q1 Plan', row: 2, column: 2 })
    expect(parseTargetText('Sheet2!B5')).toEqual({ kind: 'cell', sheet: 'Sheet2', row: 4, column: 1 })
    expect(parseTargetText('Revenue')).toEqual({ kind: 'name', name: 'Revenue' })
    expect(parseTargetText('=1+2')).toBeNull()
    expect(splitSheetRef("'It''s'!A1")).toEqual({ sheet: "It's", ref: 'A1' })
  })
})
