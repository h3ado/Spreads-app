import type { Injector, IWorkbookData } from '@univerjs/presets'
import { IUniverInstanceService } from '@univerjs/presets'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { type CheckReader, type CheckValue, evaluateRule } from '../../src/checks/evaluate'
import { type CheckRule, CHECKS_RESOURCE, type ChecksState, readChecks } from '../../src/checks/model'
import { ChecksRunner } from '../../src/checks/runner'
import { ChecksStore } from '../../src/checks/store'
import { exportWorkbook, importBytes, readParts } from '../io/helpers'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

/** A reader over plain rows on sheets "s1" (Data) and "s2" (Other). */
function reader(sheets: Record<string, Array<Array<CheckValue>>>): CheckReader {
  const names: Record<string, string> = { data: 's1', other: 's2' }
  return {
    sheetIdOf: (name) => names[name.toLowerCase()] ?? null,
    value: (sheetId, row, column) => sheets[sheetId]?.[row]?.[column] ?? null,
    extent: (sheetId) => ({ endRow: (sheets[sheetId]?.length ?? 1) - 1, endColumn: Math.max(0, ...(sheets[sheetId] ?? [[]]).map((r) => r.length - 1)) }),
  }
}

const rule = (patch: Partial<CheckRule>): CheckRule => ({ id: 'r', name: 'Rule', kind: 'notBlank', severity: 'error', sheetId: 's1', ...patch })

describe('check rules', () => {
  const data = reader({
    s1: [
      [1, 2, 3],
      [1.0004, 2, 'x'],
      [null, { error: '#DIV/0!' }, 3],
      ['a', 'A', 5],
    ],
    s2: [[6], [6.01]],
  })

  it('A equals B, within a tolerance, against a range, a cell or a number', () => {
    expect(evaluateRule(rule({ kind: 'equals', range: 'A1:B1', other: 'A2:B2' }), data)).toMatchObject({ status: 'fail', failed: 1, cells: [{ row: 0, column: 0 }] })
    expect(evaluateRule(rule({ kind: 'equals', range: 'A1:B1', other: 'A2:B2', tolerance: 0.001 }), data).status).toBe('pass')
    expect(evaluateRule(rule({ kind: 'equals', range: 'Other!A1', other: 'Other!A2', tolerance: 0.02 }), data).status).toBe('pass')
    expect(evaluateRule(rule({ kind: 'equals', range: 'C1', expected: 3 }), data).status).toBe('pass')
    expect(evaluateRule(rule({ kind: 'equals', range: 'A4', other: 'B4' }), data).status).toBe('pass')
    expect(evaluateRule(rule({ kind: 'equals', range: 'A1:B2', other: 'A1:C1' }), data).status).toBe('invalid')
  })

  it('range sums to a number or a cell', () => {
    expect(evaluateRule(rule({ kind: 'sum', range: 'A1:A2', expected: 2 }), data).status).toBe('fail')
    expect(evaluateRule(rule({ kind: 'sum', range: 'A1:A2', expected: 2, tolerance: 0.001 }), data).status).toBe('pass')
    expect(evaluateRule(rule({ kind: 'sum', range: 'C1', other: 'C3' }), data).status).toBe('pass')
    expect(evaluateRule(rule({ kind: 'sum', range: 'B1:B3', expected: 4 }), data)).toMatchObject({ status: 'fail', detail: 'B3 is #DIV/0!, so the sum is too' })
  })

  it('between, no errors, not blank, unique', () => {
    expect(evaluateRule(rule({ kind: 'between', range: 'C1:C4', min: 0, max: 4 }), data)).toMatchObject({ status: 'fail', failed: 2 })
    expect(evaluateRule(rule({ kind: 'between', range: 'A1:A2', min: 1 }), data).status).toBe('pass')
    expect(evaluateRule(rule({ kind: 'noErrors', range: 'A1:C4' }), data)).toMatchObject({ status: 'fail', failed: 1, cells: [{ row: 2, column: 1 }] })
    expect(evaluateRule(rule({ kind: 'notBlank', range: 'A1:A4' }), data)).toMatchObject({ status: 'fail', failed: 1 })
    // "a" and "A" are the same value; 2 appears twice in column B.
    expect(evaluateRule(rule({ kind: 'unique', range: 'A4:B4' }), data).failed).toBe(2)
    expect(evaluateRule(rule({ kind: 'unique', range: 'B1:B2' }), data).failed).toBe(2)
    expect(evaluateRule(rule({ kind: 'unique', range: 'C1:C2' }), data).status).toBe('pass')
  })

  it('uses the custom message, and skips rules that are off', () => {
    expect(evaluateRule(rule({ range: 'A3', message: 'Fill in the rate' }), data).detail).toBe('Fill in the rate')
    expect(evaluateRule(rule({ range: 'A3', enabled: false }), data).status).toBe('off')
    expect(evaluateRule(rule({ range: 'Nope!A1' }), data).status).toBe('invalid')
  })

  it('reads stored rules defensively', () => {
    expect(readChecks({ rules: [{ kind: 'bogus', sheetId: 's' }, { kind: 'sum', sheetId: 's', range: 'A1:A3', expected: '7', tolerance: 0.5 }] }).rules)
      .toEqual([{ id: 'check-1', name: 'Range sums to', kind: 'sum', severity: 'error', sheetId: 's', range: 'A1:A3', tolerance: 0.5 }])
  })
})

describe('checks on the live workbook', () => {
  let engine: HeadlessEngine | null = null
  let runner: ChecksRunner | null = null
  afterEach(() => {
    runner?.dispose()
    engine?.dispose()
    runner = null
    engine = null
    vi.useRealTimers()
  })

  function open() {
    engine = createHeadlessEngine({ workbook: { id: 'book', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Data', rowCount: 60000, columnCount: 20 } } } as Partial<IWorkbookData> })
    const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
    injector.get(IUniverInstanceService).focusUnit('book')
    const store = new ChecksStore(injector)
    runner = new ChecksRunner(engine.univerAPI, store, { delay: 40 })
    return { store, runner, engine }
  }

  it('evaluates custom formulas with the engine and leaves the cells untouched', async () => {
    const { store, runner, engine } = open()
    await engine.set({ A1: 10, A2: 20, A3: '=A1+A2' })
    const before = JSON.stringify(engine.snapshot().sheets)
    store.set('book', { version: 1, rules: [
      rule({ id: 'f1', name: 'Total ties', kind: 'formula', formula: '=A3=SUM(A1:A2)', range: 'A3' }),
      rule({ id: 'f2', name: 'Big', kind: 'formula', formula: 'A3>100', range: 'A3', severity: 'warning' }),
      rule({ id: 'n', name: 'Inputs', kind: 'notBlank', range: 'A1:A2' }),
    ] })
    const summary = (await runner.runAll())!
    expect(summary.results.map((r) => [r.id, r.status])).toEqual([['f1', 'pass'], ['f2', 'fail'], ['n', 'pass']])
    expect(summary).toMatchObject({ passed: 2, failed: 1, errors: 0, warnings: 1 })
    expect(summary.results[1].cells).toEqual([{ sheetId: 's1', row: 2, column: 0 }])
    // Running checks writes nothing: same cells, no undo entries beyond the rule change.
    expect(JSON.stringify(engine.snapshot().sheets)).toBe(before)
  })

  it('reruns after an edit, debounced, and only the rules the edit touched', async () => {
    const { store, runner, engine } = open()
    await engine.set({ A1: 1, B1: 1 })
    store.set('book', { version: 1, rules: [rule({ id: 'a', kind: 'notBlank', range: 'A1:A2' }), rule({ id: 'b', kind: 'equals', range: 'A1', other: 'B1' })] })
    await runner.runAll()
    const runs = runner.runs
    engine.univerAPI.getActiveWorkbook()!.getActiveSheet().getRange('A2').setValue(5)
    engine.univerAPI.getActiveWorkbook()!.getActiveSheet().getRange('B1').setValue(2)
    // Two edits within the delay: one run.
    await new Promise((resolve) => setTimeout(resolve, 120))
    expect(runner.runs).toBe(runs + 1)
    expect(runner.results().results.map((r) => [r.id, r.status])).toEqual([['a', 'pass'], ['b', 'fail']])
  })

  it('gives the AI and scripts the results through checks.results()', async () => {
    const { store, runner, engine } = open()
    await engine.set({ A1: 1 })
    store.set('book', { version: 1, rules: [rule({ id: 'a', name: 'Rates filled', kind: 'notBlank', range: 'A1:A2' })] })
    const { setChecksApi } = await import('../../src/checks/current')
    const { runReadTool } = await import('../../src/ai/tools/read')
    setChecksApi({ results: () => runner.results(), runAll: () => runner.runAll() })
    try {
      const text = await runReadTool({ univerAPI: engine.univerAPI }, 'list_test_results', {})
      expect(JSON.parse(text)).toMatchObject({ passed: 0, failed: 1, tests: [{ name: 'Rates filled', status: 'fail', cells: ['Data!A2'] }] })
    } finally {
      setChecksApi(null)
    }
  })

  it('keeps results of rules on sheets that did not change', async () => {
    const { store, runner } = open()
    store.set('book', { version: 1, rules: [rule({ id: 'a', kind: 'notBlank', range: 'A1' })] })
    await runner.runAll()
    const first = runner.results().results[0]
    runner.schedule(new Set(['another-sheet']))
    await new Promise((resolve) => setTimeout(resolve, 80))
    expect(runner.results().results[0]).toBe(first)
  })

  it('runs 200 rules on a sheet of 50k formulas quickly', async () => {
    const { store, runner, engine } = open()
    const sheet = engine.univerAPI.getActiveWorkbook()!.getActiveSheet()
    const rows = 50_000
    sheet.getRange(0, 0, rows, 1).setValues(Array.from({ length: rows }, (_, i) => [i]))
    sheet.getRange(0, 1, rows, 1).setValues(Array.from({ length: rows }, (_, i) => [`=A${i + 1}*2`]))
    await engine.univerAPI.getFormula().onCalculationResultApplied(60_000)
    const kinds: Array<Partial<CheckRule>> = [
      { kind: 'between', min: 0, max: 1e6 }, { kind: 'noErrors' }, { kind: 'notBlank' }, { kind: 'unique' }, { kind: 'sum', expected: -1 },
    ]
    const rules = Array.from({ length: 200 }, (_, i) => {
      const start = (i * 250) % (rows - 250)
      return rule({ id: `r${i}`, ...kinds[i % kinds.length], range: `B${start + 1}:B${start + 250}` })
    })
    store.set('book', { version: 1, rules })
    await runner.runAll()
    const started = performance.now()
    const summary = (await runner.runAll())!
    const elapsed = performance.now() - started
    if (process.env.CHECKS_BENCH) console.log(`200 rules x 250 cells over 50k formulas: ${elapsed.toFixed(1)} ms (runner says ${summary.elapsedMs.toFixed(1)} ms)`)
    expect(summary.failed).toBe(40)
    expect(elapsed).toBeLessThan(process.env.CHECKS_BENCH ? 50 : 500)
  }, 120_000)
})

describe('checks in .xlsx', () => {
  it('keep their rules through export and import, in a part Excel ignores', async () => {
    const state: ChecksState = { version: 1, rules: [rule({ id: 'x', name: 'Totals tie', kind: 'sum', range: 'A1:A3', other: 'A4', tolerance: 0.01, message: 'Check the total' })] }
    const bytes = await exportWorkbook({ sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Data', cellData: { 0: { 0: { v: 1 } } } } }, resources: [{ name: CHECKS_RESOURCE, data: JSON.stringify(state) }] } as unknown as Partial<IWorkbookData>)
    const parts = await readParts(bytes)
    expect(parts.paths.some((p) => /^customXml\/item\d+\.xml$/.test(p))).toBe(true)
    const back = await importBytes('back.xlsx', bytes)
    const sheetId = Object.keys(back.workbook.sheets!)[0]
    expect(back.resource<ChecksState>(CHECKS_RESOURCE)).toEqual({ version: 1, rules: [{ ...state.rules[0], sheetId }] })
  })
})
