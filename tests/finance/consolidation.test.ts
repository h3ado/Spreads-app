import type { ICellData, Injector, IWorkbookData, Workbook } from '@univerjs/presets'
import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { suggestAccount } from '../../src/finance/consolidation/accounts'
import {
  autoMap, buildConsolidation, type Consolidation, type ConsolidationOptions, consolidationProblem, modelSource, sheetSource, suggestPairs, timelineOfSource,
} from '../../src/finance/consolidation/build'
import { findModelTargets } from '../../src/finance/schedules/common'
import { buildThreeStatement, defaultOptions } from '../../src/finance/templates/three-statement'
import { runIntegrity } from '../../src/finance/integrity/engine'
import { readIntegrityView } from '../../src/finance/integrity/view'
import { ChecksRunner } from '../../src/checks/runner'
import { ChecksStore } from '../../src/checks/store'
import { setTimelineService } from '../../src/finance/timeline/api'
import { setTimelines } from '../../src/finance/timeline/functions'
import { TimelineService } from '../../src/finance/timeline/service'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

/**
 * Two entities, hand-calculated (README "Consolidation"):
 * Parent (USD) lends to Sub (EUR) and owns 80% of it. Rates USD per EUR: closing 1.10 / 1.20,
 * average 1.05 / 1.15, historical 1.00.
 */
const PARENT: Array<[string, number, number]> = [
  ['Revenue', 500, 600],
  ['Cost of sales', -300, -350],
  ['Net income', 200, 250],
  ['Cash', 290, 530],
  ['Loan to Sub (intercompany)', 110, 120],
  ['Investment in Sub', 400, 400],
  ['Total assets', 800, 1050],
  ['Share capital', 600, 600],
  ['Retained earnings', 200, 450],
  ['Total equity', 800, 1050],
]
const SUB: Array<[string, number, number]> = [
  ['Revenue', 300, 400],
  ['Cost of sales', -200, -250],
  ['Net income', 100, 150],
  ['Cash', 150, 280],
  ['PP&E', 450, 470],
  ['Total assets', 600, 750],
  ['Loan from Parent (intercompany)', 100, 100],
  ['Share capital', 400, 400],
  ['Retained earnings', 100, 250],
  ['Total liabilities and equity', 600, 750],
]

/** Totals as formulas over the lines above them (as a real trial balance or model has). */
const TOTALS: Record<string, string> = { 'Net income': 'SUM(#2:#3)', 'Total assets': 'SUM(#5:#7)', 'Total equity': 'SUM(#9:#10)', 'Total liabilities and equity': 'SUM(#8:#10)' }

function sheetData(id: string, name: string, lines: Array<[string, number, number]>) {
  const cellData: Record<number, Record<number, ICellData>> = { 0: { 0: { v: name, t: 1 }, 1: { v: 'FY2025', t: 1 }, 2: { v: 'FY2026', t: 1 } } }
  lines.forEach(([label, a, b], i) => {
    const total = TOTALS[label]
    const sub = name === 'Sub' && label === 'Total assets' ? 'SUM(#5:#6)' : total
    cellData[i + 1] = { 0: { v: label, t: 1 }, 1: sub ? { f: `=${sub.replace(/#/g, 'B')}`, v: a } : { v: a, t: 2 }, 2: sub ? { f: `=${sub.replace(/#/g, 'C')}`, v: b } : { v: b, t: 2 } }
  })
  return { id, name, rowCount: 2100, columnCount: 60, cellData }
}

const BOOK = {
  id: 'book', sheetOrder: ['p', 's'],
  sheets: { p: sheetData('p', 'Parent', PARENT), s: sheetData('s', 'Sub', SUB) },
} as unknown as Partial<IWorkbookData>

interface Ctx { engine: HeadlessEngine; injector: Injector; service: TimelineService; checks: ChecksStore; runner: ChecksRunner; settle(): Promise<void> }
let ctx: Ctx | null = null
afterEach(() => {
  ctx?.runner.dispose()
  ctx?.checks.dispose()
  ctx?.service.dispose()
  ctx?.engine.dispose()
  ctx = null
  setTimelineService(null)
  setTimelines({})
})

function setup(book: Partial<IWorkbookData> = BOOK): Ctx {
  const engine = createHeadlessEngine({ workbook: structuredClone(book) })
  const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
  injector.get(IUniverInstanceService).focusUnit('book')
  const service = new TimelineService(injector)
  setTimelineService(service)
  service.store.subscribe(() => setTimelines(service.all()))
  const checks = new ChecksStore(injector)
  const runner = new ChecksRunner(engine.univerAPI, checks, { delay: 5 })
  const settle = async () => {
    setTimelines(service.all())
    engine.univerAPI.getFormula().executeCalculation()
    await engine.univerAPI.getFormula().onCalculationResultApplied()
  }
  ctx = { engine, injector, service, checks, runner, settle }
  return ctx
}

const workbook = (c: Ctx) => c.injector.get(IUniverInstanceService).getUnit<Workbook>('book', UniverInstanceType.UNIVER_SHEET)!

function options(c: Ctx, patch: Partial<ConsolidationOptions> = {}): ConsolidationOptions {
  const api = c.engine.univerAPI
  const parent = sheetSource(api, 'book', 'p')!
  const sub = sheetSource(api, 'book', 's')!
  const entities: ConsolidationOptions['entities'] = [
    { name: 'Parent', currency: 'USD', ownership: 1, parent: true, source: parent, lines: autoMap(api, 'book', parent) },
    { name: 'Sub', currency: 'EUR', ownership: 0.8, source: sub, lines: autoMap(api, 'book', sub), rates: { closing: [1.1, 1.2], average: [1.05, 1.15], historical: 1 } },
  ]
  return {
    unitId: 'book', presentationCurrency: 'USD',
    timeline: { firstPeriodStart: '2025-01-01', periodicity: 'year', count: 2, fiscalYearEndMonth: 12 },
    entities, pairs: suggestPairs(entities), tolerance: 0.5,
    ...patch,
  }
}

function errorsIn(c: Ctx, sheetId: string): string[] {
  const out: string[] = []
  workbook(c).getSheetBySheetId(sheetId)!.getCellMatrix().forValue((row, column, cell) => {
    if (typeof cell?.v === 'string' && /^#[A-Z/0!?_]+/.test(cell.v)) out.push(`${row},${column}: ${cell.v} ${cell.f ?? ''}`)
    if (cell?.f && (cell.v === undefined || cell.v === null)) out.push(`${row},${column}: not calculated ${cell.f}`)
  })
  return out
}

function reader(c: Ctx, k: Consolidation) {
  const sheet = () => workbook(c).getSheetBySheetId(k.workings.id)!
  const value = (key: string, p: number): number => {
    const row = k.rows[key]
    if (row === undefined) throw new Error(`no row ${key}`)
    const cell = sheet().getCellRaw(row, k.timeline.columns[p])
    if (typeof cell?.v !== 'number') throw new Error(`${key}[${p}] = ${JSON.stringify(cell?.v)} (${cell?.f ?? ''})`)
    return cell.v
  }
  const both = (key: string) => [value(key, 0), value(key, 1)].map((x) => Math.round(x * 1e6) / 1e6)
  const summary = (account: string, column: number) => {
    const v = workbook(c).getSheetBySheetId(k.sheet.id)!.getCellRaw(k.summary.rows[account], column)?.v
    return typeof v === 'number' ? Math.round(v * 1e6) / 1e6 : v
  }
  return { value, both, summary }
}

const findings = (c: Ctx) => runIntegrity(readIntegrityView(c.injector, 'book')!).findings.map((f) => `${f.rule}@${f.sheetId}!${f.row},${f.column}: ${f.message}`)

describe('consolidation: mapping', () => {
  it('suggests group accounts by label and skips totals', () => {
    expect(suggestAccount('Revenue')).toBe('revenue')
    expect(suggestAccount('Cost of goods sold')).toBe('cogs')
    expect(suggestAccount('Loan to Sub (intercompany)')).toBe('icReceivable')
    expect(suggestAccount('Loan from Parent (intercompany)')).toBe('icPayable')
    expect(suggestAccount('Intercompany revenue')).toBe('icRevenue')
    expect(suggestAccount('Accounts payable')).toBe('payables')
    expect(suggestAccount('PP&E, net')).toBe('ppe')
    expect(suggestAccount('Investment in Sub')).toBe('investment')
    expect(suggestAccount('Retained earnings')).toBe('retained')
    for (const total of ['Net income', 'Total assets', 'EBITDA', 'Gross profit', 'Balance check (assets − (liabilities + equity))', 'Total liabilities and equity']) expect(suggestAccount(total)).toBe('')
  })

  it('reads a trial-balance sheet, auto-maps it and pairs the intercompany loan', () => {
    const c = setup()
    const o = options(c)
    expect(o.entities[0].source).toMatchObject({ labelColumn: 0, firstColumn: 1 })
    expect(o.entities[0].lines.filter((l) => l.account).map((l) => `${l.label}=${l.account}`)).toEqual([
      'Revenue=revenue', 'Cost of sales=cogs', 'Cash=cash', 'Loan to Sub (intercompany)=icReceivable', 'Investment in Sub=investment', 'Share capital=shareCapital', 'Retained earnings=retained',
    ])
    expect(o.pairs).toEqual([{ kind: 'balance', from: 0, to: 1 }])
    expect(consolidationProblem(o)).toBeNull()
    expect(consolidationProblem({ ...o, pairs: [] })).toMatch(/pair its intercompany receivable/)
    expect(consolidationProblem({ ...o, entities: o.entities.map((e) => ({ ...e, parent: false })) })).toMatch(/one parent/)
    expect(consolidationProblem({ ...o, entities: [o.entities[0], { ...o.entities[1], rates: undefined }] })).toMatch(/closing and average rates/)
  })
})

describe('consolidation (real engine)', () => {
  it('two entities, one in EUR, an intercompany loan and 80% ownership: hand-calculated translation, eliminations, NCI and checks; one undo step', async () => {
    const c = setup()
    const k = await buildConsolidation(c.engine.univerAPI, options(c), { checks: c.checks })
    await c.settle()
    expect(errorsIn(c, k.workings.id)).toEqual([])
    expect(errorsIn(c, k.sheet.id)).toEqual([])
    const { both, summary } = reader(c, k)
    // Sub translated: P&L at the average rate, balances at closing, equity historical, RE rolled forward.
    expect(both('e1.t.revenue')).toEqual([315, 460])
    expect(both('e1.t.cogs')).toEqual([-210, -287.5])
    expect(both('e1.t.cash')).toEqual([165, 336])
    expect(both('e1.t.ppe')).toEqual([495, 564])
    expect(both('e1.t.icPayable')).toEqual([110, 120])
    expect(both('e1.t.shareCapital')).toEqual([400, 400])
    expect(both('e1.t.retained')).toEqual([100, 272.5])
    expect(both('e1.t.cta')).toEqual([50, 107.5])
    expect(both('e1.t.equity')).toEqual([550, 780])
    // Eliminations.
    expect(both('pb0.diff')).toEqual([0, 0])
    expect(both('x.icReceivable')).toEqual([-110, -120])
    expect(both('x.icPayable')).toEqual([-110, -120])
    expect(both('x.investment')).toEqual([-400, -400])
    expect(both('x.goodwill')).toEqual([80, 80])
    expect(both('x.shareCapital')).toEqual([-400, -400])
    expect(both('x.retained')).toEqual([-20, -54.5])
    expect(both('x.cta')).toEqual([-10, -21.5])
    expect(both('x.nci')).toEqual([110, 156])
    expect(both('check.elimsBs')).toEqual([0, 0])
    expect(both('check.elimsPl')).toEqual([0, 0])
    // Group.
    expect(both('g.revenue')).toEqual([815, 1060])
    expect(both('g.cogs')).toEqual([-510, -637.5])
    expect(both('g.ni')).toEqual([305, 422.5])
    expect(both('g.nciNi')).toEqual([21, 34.5])
    expect(both('g.ownersNi')).toEqual([284, 388])
    expect(both('g.cash')).toEqual([455, 866])
    expect(both('g.icReceivable')).toEqual([0, 0])
    expect(both('g.goodwill')).toEqual([80, 80])
    expect(both('g.assets')).toEqual([1030, 1510])
    expect(both('g.liabilities')).toEqual([0, 0])
    expect(both('g.shareCapital')).toEqual([600, 600])
    expect(both('g.retained')).toEqual([280, 668])
    expect(both('g.cta')).toEqual([40, 86])
    expect(both('g.nci')).toEqual([110, 156])
    expect(both('g.equity')).toEqual([1030, 1510])
    expect(both('check.balance')).toEqual([0, 0])
    expect(both('check.local')).toEqual([0, 0])
    expect(both('ic.max')).toEqual([0, 0])
    // The summary sheet shows period 2 (no actuals: the last period) as columns.
    const cols = k.summary.columns
    expect(summary('revenue', cols.entities[0])).toBe(600)
    expect(summary('revenue', cols.entities[1])).toBe(460)
    expect(summary('revenue', cols.group)).toBe(1060)
    expect(summary('icPayable', cols.eliminations)).toBe(-120)
    expect(summary('assets', cols.group)).toBe(1510)
    expect(summary('equity', cols.entities[1])).toBe(780)
    expect(summary('check', cols.group)).toBe(0)
    expect(summary('check', cols.eliminations)).toBe(0)
    // Period 1 on the summary.
    await c.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(k.sheet.id)!.getRange(k.summary.periodCell.row, k.summary.periodCell.column).setValue(1)
    await c.settle()
    expect(summary('ni', cols.group)).toBe(305)
    expect(summary('cta', cols.group)).toBe(40)
    // Names, checks clean, one undo step.
    expect(k.names).toMatchObject({ Check_Balance: 'Cons_Check_Balance', Check_Elims: 'Cons_Check_Elims', IC_Mismatch: 'Cons_IC_Mismatch', Tolerance: 'Cons_Tolerance', Period: 'Cons_Period' })
    expect(findings(c)).toEqual([])
    const sheets = () => workbook(c).getSheets().length
    expect(sheets()).toBe(4)
    // Undo the period change, then the build (one step: both sheets, the timeline and the names).
    await c.injector.get(ICommandService).executeCommand('univer.command.undo')
    expect(sheets()).toBe(4)
    await c.injector.get(ICommandService).executeCommand('univer.command.undo')
    expect(sheets()).toBe(2)
  })

  it('a mismatch above the tolerance is flagged, stays on the unreconciled line and the group still balances; mapping edits re-map live', async () => {
    const c = setup()
    const o = options(c, { tolerance: 1 })
    const k = await buildConsolidation(c.engine.univerAPI, o, { checks: c.checks })
    await c.settle()
    // The parent's receivable is booked at 115 in year 2 (the sub owes €100 = $120), its cash 5 more.
    await c.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('p')!.getRange('C5:C6').setValues([[535], [115]])
    await c.settle()
    const { both } = reader(c, k)
    expect(both('pb0.diff')).toEqual([0, -5])
    expect(both('x.icDiffBs')).toEqual([0, 5])
    expect(both('g.icDiffBs')).toEqual([0, 5])
    expect(both('ic.max')).toEqual([0, 5])
    expect(both('check.balance')).toEqual([0, 0])
    expect(findings(c).filter((f) => f.startsWith('block-checks')).join('\n')).toMatch(/differs from its counterparty's by 5/)
    // Re-map the sub's PP&E to other assets in the mapping table: the group moves it live.
    const sheet = workbook(c).getSheetBySheetId(k.workings.id)!
    let mapRow = -1
    sheet.getCellMatrix().forValue((row, column, cell) => {
      if (column === 3 && typeof cell?.v === 'string' && cell.v.includes('PP&E') && sheet.getCellRaw(row, 0)?.v === 'Sub') mapRow = row
    })
    expect(mapRow).toBeGreaterThan(0)
    await c.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(k.workings.id)!.getRange(mapRow, 1).setValue('Other assets')
    await c.settle()
    expect(both('g.ppe')).toEqual([0, 0])
  })

  it('a broken group balance sheet is an integrity error', async () => {
    const c = setup()
    const k = await buildConsolidation(c.engine.univerAPI, options(c), { checks: c.checks })
    await c.settle()
    const fws = c.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(k.workings.id)!
    fws.getRange(k.rows['g.cash'], k.timeline.columns[0]).setValue(999)
    await c.settle()
    expect(findings(c).join('\n')).toMatch(/block-checks.*Cons_Check_Balance.*does not balance/)
  })
})

describe('consolidation of two three-statement models', () => {
  it('auto-maps the builder’s IS and BS lines; the group balances in every period and checks clean', async () => {
    const c = setup({ id: 'book', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 100, columnCount: 30 } } } as Partial<IWorkbookData>)
    const api = c.engine.univerAPI
    for (const name of ['Parent Co', 'Euro Sub']) {
      const o = defaultOptions(new Date(2026, 5, 1))
      o.unitId = 'book'
      o.companyName = name
      await buildThreeStatement(api, o, { checks: c.checks })
    }
    await c.settle()
    const targets = findModelTargets(api, 'book')
    expect(targets).toHaveLength(2)
    const sources = targets.map((t) => modelSource(t, 'book')!)
    const lines = sources.map((s) => autoMap(api, 'book', s))
    expect(lines[0].filter((l) => l.account).map((l) => l.label)).toEqual([
      'Revenue', 'Cost of goods sold', 'SG&A', 'R&D', 'Depreciation and amortisation', 'Interest expense', 'Income tax',
      'Cash', 'Accounts receivable', 'Inventory', 'PP&E, net', 'Accounts payable', 'Debt', 'Share capital', 'Retained earnings',
    ])
    const tl = timelineOfSource('book', sources[0])!
    expect(tl).toMatchObject({ periodicity: 'year', count: 7 })
    const o: ConsolidationOptions = {
      unitId: 'book', presentationCurrency: 'USD', timeline: tl, tolerance: 0.5, pairs: [],
      entities: [
        { name: 'Parent Co', currency: 'USD', ownership: 1, parent: true, source: sources[0], lines: lines[0] },
        { name: 'Euro Sub', currency: 'EUR', ownership: 0.6, source: sources[1], lines: lines[1], rates: { closing: [1.1, 1.08, 1.12, 1.15, 1.1, 1.05, 1.2], average: [1.09, 1.1, 1.1, 1.13, 1.12, 1.08, 1.12], historical: 1.25 } },
      ],
    }
    const k = await buildConsolidation(api, o, { checks: c.checks })
    await c.settle()
    expect(errorsIn(c, k.workings.id)).toEqual([])
    const { both, value } = reader(c, k)
    for (let p = 0; p < 7; p++) {
      expect(value('check.balance', p)).toBe(0)
      expect(value('check.local', p)).toBe(0)
      expect(value('check.elimsBs', p)).toBe(0)
    }
    // The sub's equity at the historical rate is eliminated; with no investment line, that is a bargain purchase.
    expect(both('x.goodwill').every((x) => x < 0)).toBe(true)
    expect(findings(c)).toEqual([])
  })
})
