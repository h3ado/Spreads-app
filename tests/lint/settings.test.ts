import { describe, expect, it } from 'vitest'
import { TextDecoration } from '@univerjs/presets'
import { DEFAULT_UI_SETTINGS, parseUiSettings } from '../../src/app/ui-settings'
import { underlinedRuns } from '../../src/lint/decorate'
import type { LintProblem } from '../../src/lint/engine'
import { LINT_RULE_INFO, LINT_RULES } from '../../src/lint/rules'

describe('lint settings', () => {
  it('are on with every rule by default', () => {
    expect(DEFAULT_UI_SETTINGS.formulaLint).toBe(true)
    expect(parseUiSettings(null).lintRulesOff).toEqual([])
  })
  it('keep known rule ids only, once each', () => {
    const parsed = parseUiSettings(JSON.stringify({ formulaLint: false, lintRulesOff: ['empty-ref', 'nope', 'empty-ref', 3] }))
    expect(parsed.formulaLint).toBe(false)
    expect(parsed.lintRulesOff).toEqual(['empty-ref'])
    expect(parseUiSettings(JSON.stringify({ lintRulesOff: 'empty-ref' })).lintRulesOff).toEqual([])
  })
  it('describe every rule', () => {
    for (const rule of LINT_RULES) expect(LINT_RULE_INFO[rule].label.length).toBeGreaterThan(5)
  })
})

describe('underline runs', () => {
  const problem = (start: number, end: number): LintProblem => ({ rule: 'range-short', severity: 'warning', message: '', start, end })
  it('adds a wavy underline on the problem range and keeps the highlighter colours', () => {
    const runs = [{ st: 5, ed: 10, ts: { cl: { rgb: '#9b59b6' } } }]
    const out = underlinedRuns(11, runs, [problem(5, 10)])
    expect(out).toHaveLength(1)
    expect(out[0]).toMatchObject({ st: 5, ed: 10, ts: { cl: { rgb: '#9b59b6' }, ul: { t: TextDecoration.WAVE } } })
  })
  it('splits runs at the problem edges and takes old underlines out', () => {
    const out = underlinedRuns(11, [{ st: 0, ed: 11, ts: { cl: { rgb: '#000' } } }], [problem(5, 7)])
    expect(out.map((r) => [r.st, r.ed, !!r.ts?.ul])).toEqual([[0, 5, false], [5, 7, true], [7, 11, false]])
    const cleared = underlinedRuns(11, out, [])
    expect(cleared.every((r) => !r.ts?.ul)).toBe(true)
  })
})
