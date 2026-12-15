/**
 * Circularity: what Univer 1.6.3's engine does with circular references (iteration off and
 * on), the statistics and broken-loop handling added in src/finance/circularity/hook.ts,
 * the chip/panel state model, the circuit breaker, the interest-on-average-balance helper
 * and the xlsx <calcPr> round trip.
 */
import type { Injector, IWorkbookData } from '@univerjs/presets'
import { ICommandService, IUniverInstanceService } from '@univerjs/presets'
import { IDefinedNamesService } from '@univerjs/engine-formula'
import { afterEach, describe, expect, it } from 'vitest'
import { applyInterestPlan } from '../../src/finance/circularity/apply'
import { findBreaker, mergeBreakerFixes, setBreaker } from '../../src/finance/circularity/breaker'
import { changeOf, readsBreaker } from '../../src/finance/circularity/hook'
import { closedFormInterest, guessRows, type InterestPlan, interestFormula, planProblem, planWrites, rateReference } from '../../src/finance/circularity/interest'
import { type CircularRecord, circularityState, describeStatus, showChange, trendOf } from '../../src/finance/circularity/model'
import { readCircularity } from '../../src/finance/circularity/read'
import { applyIntegrityFix } from '../../src/finance/integrity/apply'
import { runIntegrity } from '../../src/finance/integrity/engine'
import { plainWorkbook } from '../../src/finance/integrity/plain'
import { setTimelineService } from '../../src/finance/timeline/api'
import { setTimelines } from '../../src/finance/timeline/functions'
import { TimelineService } from '../../src/finance/timeline/service'
import { circularCells } from '../../src/audit/model-check'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { exportWorkbook, importBytes, readParts } from '../io/helpers'

const BOOK = { id: 'book', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Model', rowCount: 200, columnCount: 30 } } } as Partial<IWorkbookData>
const OFF = { iterativeCalculation: false, maxIterations: 100, maxChange: 0.001 }
const ON = { iterativeCalculation: true, maxIterations: 100, maxChange: 0.001 }

interface Rig {
  engine: HeadlessEngine
  injector: Injector
  service: TimelineService | null
  set(cells: Record<string, string | number | null>): Promise<void>
  settings(settings: typeof ON): Promise<void>
  recalc(): Promise<void>
  get(address: string): unknown
  records(): CircularRecord[]
}

let rig: Rig | null = null
afterEach(() => {
  rig?.service?.dispose()
  rig?.engine.dispose()
  rig = null
  setTimelineService(null)
  setTimelines({})
})

function setup(): Rig {
  const engine = createHeadlessEngine({ workbook: structuredClone(BOOK) })
  const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
  injector.get(IUniverInstanceService).focusUnit('book')
  const workbook = engine.univerAPI.getActiveWorkbook()!
  const api = engine.univerAPI
  /** Runs `trigger` and waits for the engine's report of circular references, which comes after the values. */
  const calculated = async (trigger: () => unknown) => {
    let off: { dispose(): void } | null = null
    const reported = new Promise<void>((resolve) => {
      off = api.addEvent(api.Event.CommandExecuted, (command) => {
        const params = command.params as { functionsExecutedState?: number } | undefined
        if (command.id === 'formula.mutation.set-formula-calculation-notification' && params?.functionsExecutedState !== undefined) resolve()
      })
    })
    await trigger()
    await Promise.race([reported, new Promise((resolve) => setTimeout(resolve, 1_000))])
    off!.dispose()
  }
  return {
    engine,
    injector,
    service: null,
    set: (cells) => calculated(() => engine.set(cells)),
    settings: (settings) => calculated(() => workbook.setCalculationSettings(settings)),
    recalc: () => calculated(() => api.getFormula().executeCalculation()),
    get: (address) => engine.get(address),
    records: () => readCircularity(injector, engine.univerAPI).loops.flatMap((l) => l.groups.flatMap((g) => g.cells.map((c) => ({ ...c, groupId: g.groupId, iterations: g.iterations })))) as CircularRecord[],
  }
}

const state = (r: Rig) => readCircularity(r.injector, r.engine.univerAPI)

/** A two-period loop: interest on the average of opening and closing debt; closing = opening + flows − interest. */
const LOOP = {
  A1: 'Rate', B1: 0.1,
  A3: 'Opening debt', B3: 1000, C3: '=B6',
  A4: 'Flows', B4: 60, C4: 50,
  A5: 'Interest', B5: '=$B$1*(B3+B6)/2', C5: '=$B$1*(C3+C6)/2',
  A6: 'Closing debt', B6: '=B3+B4-B5', C6: '=C3+C4-C5',
}

describe('what the engine does with circular references (Univer 1.6.3)', () => {
  it('iteration off: the loop is reported, new cells show 0 and keep their last value, as in Excel', async () => {
    rig = setup()
    await rig.set(LOOP)
    expect(rig.get('B5')).toBe(0)
    expect(rig.get('B6')).toBe(0)
    const off = state(rig)
    expect(off.iterative).toBe(false)
    // One strongly connected group per period, both on rows 5-6: one loop.
    expect(off.loops).toHaveLength(1)
    expect(off.loops[0].groups).toHaveLength(2)
    expect(off.loops[0].groups.map((g) => g.cells.length)).toEqual([2, 2])
    expect(off.loops[0].status).toBe('off')
    expect(off.chip).toBe('Circular references (iteration off)')
    expect(off.tone).toBe('warning')

    // Converge once, then switch iteration off: the values stay; an input edit does not recalculate the loop.
    await rig.settings(ON)
    const converged = rig.get('B5') as number
    expect(converged).toBeGreaterThan(90)
    await rig.settings(OFF)
    expect(rig.get('B5')).toBe(converged)
    await rig.set({ B4: 70 })
    expect(rig.get('B5')).toBe(converged)
    expect(state(rig).chip).toBe('Circular references (iteration off)')
  })

  it('iteration on: Gauss-Seidel per group until the change is at most Max Change; matches the closed form', async () => {
    rig = setup()
    await rig.set(LOOP)
    await rig.settings({ ...ON, maxChange: 1e-12 })
    const i1 = closedFormInterest(0.1, 1000, 60)
    const c1 = 1000 + 60 - i1
    const i2 = closedFormInterest(0.1, c1, 50)
    expect(Math.abs((rig.get('B5') as number) - i1)).toBeLessThan(1e-6)
    expect(Math.abs((rig.get('C5') as number) - i2)).toBeLessThan(1e-6)
    expect(Math.abs((rig.get('C6') as number) - (c1 + 50 - i2))).toBeLessThan(1e-6)
    const s = state(rig)
    expect(s.loops[0].status).toBe('converged')
    expect(s.loops[0].iterations).toBeGreaterThan(5)
    expect(s.loops[0].iterations).toBeLessThan(30)
    expect(s.chip).toBe(`Circular: converged in ${s.loops[0].iterations} it.`)
    expect(s.tone).toBe('ok')
    // The statistics: the largest change per iteration, falling by about rate/2 each time.
    const changes = s.loops[0].groups[0].changes
    expect(changes.length).toBe(s.loops[0].groups[0].iterations)
    expect(changes[changes.length - 1]).toBeLessThanOrEqual(1e-12)
    expect(changes[2] / changes[1]).toBeCloseTo(0.05, 2)
    expect(trendOf(changes)).toBe('settling')

    // With the default 0.001 the result is within the tolerance of the exact value.
    await rig.settings(ON)
    await rig.set({ B4: 80 })
    expect(Math.abs((rig.get('B5') as number) - closedFormInterest(0.1, 1000, 80))).toBeLessThan(0.001)
    expect(state(rig).loops[0].lastChange).toBeLessThanOrEqual(0.001)
  })

  it('x = 2x + 1 runs to Max Iterations, as Excel (2^100 − 1), and is flagged as diverging', async () => {
    rig = setup()
    await rig.settings(ON)
    await rig.set({ F1: '=2*F1+1' })
    expect(rig.get('F1') as number).toBeCloseTo(2 ** 100 - 1, -16)
    const s = state(rig)
    expect(s.loops[0].status).toBe('diverging')
    expect(s.loops[0].iterations).toBe(100)
    expect(s.suggestBreak).toBe(true)
    expect(s.chip).toMatch(/^Circular: diverging \(Δ 6\.3E\+29\)$/)
    expect(s.tone).toBe('error')
  })

  it('a loop that ends in #NUM! is an error; one that oscillates is NOT converged without diverging', async () => {
    rig = setup()
    await rig.settings(ON)
    await rig.set({ G1: '=G1*G1+2', H1: '=IF(H1>5,1,H1+1)' })
    expect(rig.get('G1')).toBe('#NUM!')
    const s = state(rig)
    // Two one-cell groups on the same row: one loop, the worst status shown.
    expect(s.loops).toHaveLength(1)
    const byColumn = (column: number) => s.loops[0].groups.find((g) => g.cells[0].column === column)!
    expect(byColumn(6).status).toBe('error')
    expect(byColumn(6).error).toBe('#NUM!')
    expect(byColumn(7).status).toBe('not-converged')
    expect(byColumn(7).iterations).toBe(100)
    expect(s.loops[0].status).toBe('error')
    expect(s.chip).toBe('Circular: NOT converged (#NUM!)')
    expect(s.suggestBreak).toBe(true)
  })
})

describe('circuit breaker', () => {
  const BROKEN = {
    ...LOOP,
    A2: 'Circularity breaker (1 = on, 0 = off)', B2: 1,
    B5: '=IF(CircBreaker=1,$B$1*(B3+B6)/2,0)', C5: '=IF(CircBreaker=1,$B$1*(C3+C6)/2,0)',
  }
  const withName = (r: Rig) => {
    const workbook = r.engine.univerAPI.getActiveWorkbook()!
    workbook.insertDefinedNameBuilder(workbook.newDefinedNameBuilder().setName('CircBreaker').setFormula('Model!$B$2').build())
  }

  it('iteration on: setting it to 0 removes the interest and the values are stable; 1 brings the loop back', async () => {
    rig = setup()
    withName(rig)
    await rig.settings(ON)
    await rig.set(BROKEN)
    expect(findBreaker(rig.engine.univerAPI.getActiveWorkbook())).toMatchObject({ name: 'CircBreaker', sheetId: 's1', row: 1, column: 1, value: 1 })
    const live = rig.get('B5') as number
    expect(live).toBeGreaterThan(90)
    expect(setBreaker(rig.injector, rig.engine.univerAPI, 0)).toBe(true)
    await rig.set({})
    expect(rig.get('B5')).toBe(0)
    expect(rig.get('B6')).toBe(1060)
    expect(rig.get('C6')).toBe(1110)
    const s = state(rig)
    expect(s.chip).toBe('Circular: broken (CircBreaker = 0)')
    // Stable: another full calculation changes nothing.
    await rig.recalc()
    expect(rig.get('C6')).toBe(1110)
    // One undo step puts the switch back.
    await rig.injector.get(ICommandService).executeCommand('univer.command.undo')
    await rig.set({})
    expect(rig.get('B2')).toBe(1)
    expect(Math.abs((rig.get('B5') as number) - live)).toBeLessThan(0.01)
  })

  it('iteration off: a loop cut by the breaker calculates without iterating and is not reported as circular', async () => {
    rig = setup()
    withName(rig)
    await rig.set({ ...BROKEN, B2: 0 })
    expect(rig.get('B6')).toBe(1060)
    expect(rig.get('C6')).toBe(1110)
    const s = state(rig)
    expect(s.loops[0].status).toBe('broken')
    expect(s.chip).toBe('Circular: broken (CircBreaker = 0)')
    expect(describeStatus(s.loops[0], s.settings)).toMatch(/Broken by the circuit breaker/)
    // Excel's warning, the status-bar note and Model Check leave it out.
    expect(circularCells(rig.injector, 'book')).toEqual([])
    // Inputs flow through.
    await rig.set({ B4: 70 })
    expect(rig.get('C6')).toBe(1120)
    // Switched back on with iteration off: a live loop again, which keeps its last values.
    await rig.set({ B2: 1 })
    expect(rig.get('B6')).toBe(1070)
    expect(state(rig).chip).toBe('Circular references (iteration off)')
    expect(circularCells(rig.injector, 'book').length).toBe(4)
  })

  it('fixes for several loops merge into one: one switch, every interest row wrapped', () => {
    const fix = (row: number, withSwitch: boolean) => ({
      label: 'Add CircBreaker',
      edits: [
        ...(withSwitch ? [{ sheetId: 's1', row: 20, column: 0, value: 'Circularity breaker (1 = on, 0 = off)' }, { sheetId: 's1', row: 20, column: 1, value: 1 }] : []),
        { sheetId: 's1', row, column: 2, value: '=IF(CircBreaker=1,1,0)' },
      ],
      names: [{ name: 'CircBreaker', ref: 'Model!$B$21' }],
    })
    const merged = mergeBreakerFixes([fix(4, true), fix(9, true), fix(4, true)])!
    expect(merged.edits.map((e) => [e.row, e.column])).toEqual([[20, 0], [20, 1], [4, 2], [9, 2]])
    expect(merged.names).toEqual([{ name: 'CircBreaker', ref: 'Model!$B$21' }])
    expect(mergeBreakerFixes([])).toBeNull()
  })

  it('the integrity quick fix adds CircBreaker and wraps the interest; the panel reuses it', async () => {
    rig = setup()
    await rig.set(LOOP)
    const view = plainWorkbook({
      sheets: { Model: Object.fromEntries(Object.entries(LOOP).map(([k, v]) => [k, v])) },
      ids: { Model: 's1' },
      iterative: false,
      circular: [{ sheetId: 's1', row: 4, column: 1 }],
    })
    const finding = runIntegrity(view, null, { rules: ['circular-no-breaker'] }).findings[0]
    expect(finding.fix?.label).toBe('Add CircBreaker and wrap the interest in IF(CircBreaker=1, …, 0)')
    applyIntegrityFix(rig.injector, rig.engine.univerAPI, finding.fix!)
    await rig.settings(ON)
    expect(rig.engine.univerAPI.getActiveWorkbook()!.getSheets()[0].getRange('B5').getFormula()).toBe('=IF(CircBreaker=1,$B$1*(B3+B6)/2,0)')
    expect(findBreaker(rig.engine.univerAPI.getActiveWorkbook())?.value).toBe(1)
    expect(setBreaker(rig.injector, rig.engine.univerAPI, 0)).toBe(true)
    await rig.set({})
    expect(rig.get('C6')).toBe(1110)
  })
})

describe('the chip and panel state', () => {
  const record = (groupId: string, row: number, column: number, extra: Partial<CircularRecord> = {}): CircularRecord => ({ sheetId: 's1', row, column, groupId, iterations: 6, converged: true, ...extra })

  it('no loops: hidden', () => {
    const s = circularityState([], ON, null)
    expect(s.none).toBe(true)
    expect(s.chip).toBe('')
  })

  it('groups per period on the same rows are one loop; the worst status wins', () => {
    const s = circularityState([
      record('a', 4, 1, { iterations: 14, changes: [5, 0.2, 0.0004], lastChange: 0.0004 }), record('a', 5, 1, { iterations: 14 }),
      record('b', 4, 2, { converged: false, iterations: 100, changes: [3, 2, 1, 0.9, 0.8, 0.7, 0.6, 0.37], lastChange: 0.37 }), record('b', 5, 2, { converged: false, iterations: 100 }),
      record('c', 9, 1, { iterations: 3 }),
    ], ON, null)
    expect(s.loops.map((l) => [l.rows, l.status, l.cellCount])).toEqual([[[4, 5], 'not-converged', 4], [[9], 'converged', 1]])
    expect(s.chip).toBe('Circular: NOT converged (Δ 0.37)')
    expect(s.tone).toBe('warning')
    expect(s.suggestBreak).toBe(false)
  })

  it('converged: the most iterations any loop used', () => {
    const s = circularityState([record('a', 1, 1, { iterations: 14 }), record('b', 3, 1, { iterations: 4 })], ON, null)
    expect(s.chip).toBe('Circular: converged in 14 it.')
  })

  it('values loaded from a file with iteration on are "as saved"', () => {
    expect(circularityState([record('a', 1, 1, { iterations: 0, converged: undefined })], ON, null).chip).toBe('Circular: values as saved')
  })

  it('trends and numbers', () => {
    expect(trendOf([1, 2, 4, 8, 16])).toBe('growing')
    expect(trendOf([16, 8, 4, 2, 1])).toBe('settling')
    expect(trendOf([5, 1, 1, 1, 1, 1, 5, 1])).toBe('stuck')
    expect(trendOf([1, Number.NaN, 0])).toBe('growing')
    expect(trendOf([1, 2])).toBe('unknown')
    expect(showChange(0.37)).toBe('0.37')
    expect(showChange(6.338e29)).toBe('6.3E+29')
    expect(showChange(0.00001)).toBe('1.0E-5')
    expect(changeOf({ v: 1 }, { v: 1.5 })).toBe(0.5)
    expect(changeOf({ v: 1 }, { v: '#NUM!' })).toBeNaN()
    expect(changeOf({ v: 'a' }, { v: 'a' })).toBe(0)
  })

  it('knows a breaker name in a formula', () => {
    expect(readsBreaker('=IF(CircBreaker=1,B1*2,0)')).toBe(true)
    expect(readsBreaker('=IF(Circ_Switch,B1,0)')).toBe(true)
    expect(readsBreaker('=IF(A1=1,"CircBreaker",0)')).toBe(false)
    expect(readsBreaker('=SWITCH(A1,1,2)')).toBe(false)
    expect(readsBreaker('=B1*(B3+B6)/2')).toBe(false)
  })
})

describe('interest on average balance helper', () => {
  const plan: InterestPlan = {
    sheetId: 's1', sheetName: 'Model', columns: [1, 2, 3, 4], closeRow: 12, open: 9, interestRow: 11, rate: 'b9', dayCount: 'actual365', breaker: 'CircBreaker',
  }

  it('writes the formulas', () => {
    expect(interestFormula(plan, 1)).toBe('=IF(CircBreaker=1,$B$9*(B10+B13)/2*PERIOD.DAYS()/365,0)')
    expect(interestFormula({ ...plan, dayCount: 'none', breaker: null }, 2)).toBe('=$B$9*(C10+C13)/2')
    expect(interestFormula({ ...plan, open: 'previous', dayCount: 'actual360' }, 2)).toBe('=IF(CircBreaker=1,$B$9*(B13+C13)/2*PERIOD.DAYS()/360,0)')
    expect(rateReference('Inputs!C4', 'Model')).toBe('Inputs!$C$4')
    expect(rateReference('Model!C4', 'Model')).toBe('$C$4')
    expect(rateReference('Rate', 'Model')).toBe('Rate')
    expect(rateReference('B1:B2', 'Model')).toBeNull()
    expect(planProblem(plan)).toBeNull()
    expect(planProblem({ ...plan, interestRow: 12 })).toMatch(/row of its own/)
    expect(planProblem({ ...plan, rate: '' })).toMatch(/rate/)
    expect(planProblem({ ...plan, columns: [] })).toMatch(/columns/)
    const writes = planWrites(plan, { lastRow: 13, labelColumn: 0, interestLabel: null, hasBreaker: false })
    expect(writes.edits[0]).toEqual({ row: 11, column: 0, value: 'Interest (on average balance)' })
    expect(writes.createBreaker).toEqual({ name: 'CircBreaker', labelRow: 15, labelColumn: 0, ref: 'Model!$B$16' })
    expect(writes.edits.slice(-2)).toEqual([{ row: 15, column: 0, value: 'Circularity breaker (1 = on, 0 = off)' }, { row: 15, column: 1, value: 1 }])
  })

  it('finds the rows of a schedule by their labels', () => {
    expect(guessRows([
      { row: 8, text: 'Interest rate' }, { row: 9, text: 'Opening debt' }, { row: 10, text: 'Repayment' },
      { row: 11, text: 'Interest expense' }, { row: 12, text: 'Closing debt' },
    ])).toEqual({ closeRow: 12, openRow: 9, interestRow: 11, rateRow: 8 })
    expect(guessRows([{ row: 3, text: 'Ending balance' }, { row: 4, text: 'Interest income' }])).toEqual({ closeRow: 3, openRow: null, interestRow: null, rateRow: null })
  })

  it('on a debt schedule under a quarterly timeline: one undo step, iteration on, matches the closed form per period', async () => {
    rig = setup()
    const service = new TimelineService(rig.injector)
    rig.service = service
    setTimelineService(service)
    service.store.subscribe(() => setTimelines(service.all()))
    await service.insert('book', { name: 'Main', sheetId: 's1', anchor: { row: 0, column: 0 }, firstPeriodStart: '2025-01-01', periodicity: 'quarter', count: 4, fiscalYearEndMonth: 12 })
    setTimelines(service.all())
    await rig.set({
      A9: 'Interest rate', B9: 0.08,
      A10: 'Opening debt', B10: 1000, C10: '=B13', D10: '=C13', E10: '=D13',
      A11: 'Repayment', B11: -50, C11: -50, D11: -50, E11: -50,
      A13: 'Closing debt', B13: '=B10+B11-B12', C13: '=C10+C11-C12', D13: '=D10+D11-D12', E13: '=E10+E11-E12',
    })
    expect(rig.engine.getRange('B4:E4')[0]).toEqual([90, 91, 92, 92])
    const result = applyInterestPlan(rig.injector, rig.engine.univerAPI, plan, { iteration: { maxIterations: 100, maxChange: 1e-9 } })
    expect(result).toEqual({ cells: 7, createdBreaker: 'CircBreaker', iterationTurnedOn: true })
    await rig.set({})
    let open = 1000
    for (const [i, days] of [90, 91, 92, 92].entries()) {
      const column = 'BCDE'[i]
      const interest = closedFormInterest(0.08, open, -50, days / 365)
      expect(Math.abs((rig.get(`${column}12`) as number) - interest)).toBeLessThan(1e-6)
      open = open - 50 - interest
      expect(Math.abs((rig.get(`${column}13`) as number) - open)).toBeLessThan(1e-6)
    }
    expect(rig.get('A12')).toBe('Interest (on average balance)')
    expect(rig.get('A15')).toBe('Circularity breaker (1 = on, 0 = off)')
    const s = state(rig)
    expect(s.chip).toMatch(/^Circular: converged in \d+ it\.$/)
    expect(s.loops).toHaveLength(1)
    expect(s.breaker).toMatchObject({ name: 'CircBreaker', value: 1 })

    // Break: interest 0, closing = opening + flows.
    setBreaker(rig.injector, rig.engine.univerAPI, 0)
    await rig.set({})
    expect(rig.engine.getRange('B12:E12')[0]).toEqual([0, 0, 0, 0])
    expect(rig.get('E13')).toBe(800)
    expect(state(rig).chip).toBe('Circular: broken (CircBreaker = 0)')

    // Undo the switch, then undo the helper: ONE step removes formulas, label, switch, name and the setting.
    const commands = rig.injector.get(ICommandService)
    await commands.executeCommand('univer.command.undo')
    await commands.executeCommand('univer.command.undo')
    await rig.set({})
    expect(rig.engine.getRange('A12:E12')[0]).toEqual([null, null, null, null, null])
    expect(rig.get('A15')).toBeNull()
    expect(Object.keys(rig.injector.get(IDefinedNamesService).getDefinedNameMap('book') ?? {}).some((id) => rig!.injector.get(IDefinedNamesService).getValueById('book', id)?.name === 'CircBreaker')).toBe(false)
    expect(rig.engine.univerAPI.getActiveWorkbook()!.getWorkbook().getCalculationSettings().iterativeCalculation).toBe(false)
  })

  it('uses an existing breaker and leaves iteration alone when not asked', async () => {
    rig = setup()
    const workbook = rig.engine.univerAPI.getActiveWorkbook()!
    workbook.insertDefinedNameBuilder(workbook.newDefinedNameBuilder().setName('Circ_Switch').setFormula('Model!$H$1').build())
    await rig.set({ H1: 1, B9: 0.08, B10: 1000, B13: '=B10-B12' })
    const result = applyInterestPlan(rig.injector, rig.engine.univerAPI, { ...plan, columns: [1], dayCount: 'none' })
    expect(result).toEqual({ cells: 2, createdBreaker: null, iterationTurnedOn: false })
    expect(workbook.getSheets()[0].getRange('B12').getFormula()).toBe('=IF(Circ_Switch=1,$B$9*(B10+B13)/2,0)')
    expect(workbook.getWorkbook().getCalculationSettings().iterativeCalculation).toBe(false)
  })
})

describe('settings in files', () => {
  it('xlsx keeps iterate, iterateCount and iterateDelta, and the breaker name', async () => {
    rig = setup()
    const workbook = rig.engine.univerAPI.getActiveWorkbook()!
    workbook.insertDefinedNameBuilder(workbook.newDefinedNameBuilder().setName('CircBreaker').setFormula('Model!$B$2').build())
    await rig.set({ B2: 1 })
    workbook.setCalculationSettings({ iterativeCalculation: true, maxIterations: 100, maxChange: 0.001 })
    const bytes = await exportWorkbook(rig.engine.snapshot())
    const xml = await (await readParts(bytes)).text('xl/workbook.xml')
    expect(xml).toMatch(/<calcPr [^>]*iterate="1"/)
    expect(xml).toMatch(/iterateCount="100"/)
    expect(xml).toMatch(/iterateDelta="0.001"/)
    expect(xml).toMatch(/<definedName name="CircBreaker"[^>]*>Model!\$B\$2<\/definedName>/)
    const again = await importBytes('again.xlsx', bytes)
    expect(again.workbook.calculationSettings).toEqual({ iterativeCalculation: true, maxIterations: 100, maxChange: 0.001 })
  })
})

