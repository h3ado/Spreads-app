import type { ICellData, Injector, IWorkbookData } from '@univerjs/presets'
import { ICommandService, IUniverInstanceService } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { AuditTrailStore } from '../../src/audit-trail/store'
import { emptySettings } from '../../src/audit-trail/model'
import {
  a1, checkSubmission, lockedEditText, newBudgetId, newToken, parseAreaA1, progress, readIssued, readManifest, readSection, structureOf, subtractAreas,
  WHOLE_SHEET, type BudgetView, type ReturnedFile,
} from '../../src/finance/budgets/model'
import { BudgetService, STATUS_FIRST_ROW } from '../../src/finance/budgets/service'
import { followBudgetSections } from '../../src/finance/budgets/store'
import { runIntegrity } from '../../src/finance/integrity/engine'
import { readIntegrityView } from '../../src/finance/integrity/view'
import { setTimelineService } from '../../src/finance/timeline/api'
import { setTimelines } from '../../src/finance/timeline/functions'
import { TimelineService } from '../../src/finance/timeline/service'
import { decodeFile, encodeFile, FileReport } from '../../src/io'
import { cellAccess } from '../../src/workbook/protection/model'
import { ProtectionFeature } from '../../src/workbook/protection/feature'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

// ------------------------------------------------------------------ pure

describe('budgets: pure rules', () => {
  it('reads stored sections defensively', () => {
    expect(readSection({ area: { startRow: 1, endRow: 0, startColumn: 1, endColumn: 2 }, sheetId: 's', timelineId: 't' }, 'a')).toBeNull()
    const s = readSection({ name: 'Sales‮', owner: ' Ann ', sheetId: 's1', timelineId: 't1', area: { startRow: 8, endRow: 9, startColumn: 1, endColumn: 12 }, status: 'bogus', history: [{ at: 1, token: 'zz' }], due: 'soon' }, 'abc')!
    expect(s).toMatchObject({ name: 'Sales', owner: 'Ann', status: 'not-sent', history: [] })
    expect(s.due).toBeUndefined()
    expect(readManifest({ kind: 'budget-template', version: 1, budgetId: 'x', token: newToken(), hash: 'a'.repeat(64), sectionIds: ['s1'] })).toBeNull()
    expect(readManifest({ kind: 'budget-template', version: 1, budgetId: newBudgetId(), token: newToken(), hash: 'a'.repeat(64), sectionIds: ['s1'] })).not.toBeNull()
    expect(readIssued({ token: 'abc', hash: 'a'.repeat(64), sections: [] }, 'abc')).toBeNull()
  })

  it('counts progress and subtracts locked areas from the sheet', () => {
    const sec = (status: string) => readSection({ sheetId: 's', timelineId: 't', area: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }, status }, 'x')!
    expect(progress([sec('approved'), sec('locked'), sec('submitted')]).text).toBe('2 of 3 approved')
    const parts = subtractAreas([{ startRow: 0, endRow: 9, startColumn: 0, endColumn: 9 }], [{ startRow: 2, endRow: 3, startColumn: 2, endColumn: 4 }])
    const cells = new Set<string>()
    for (const p of parts) for (let r = p.startRow; r <= p.endRow; r++) for (let c = p.startColumn; c <= p.endColumn; c++) cells.add(`${r},${c}`)
    expect(cells.size).toBe(100 - 6)
    expect(cells.has('2,3')).toBe(false)
    expect(subtractAreas([WHOLE_SHEET], [{ startRow: 5, endRow: 5, startColumn: 1, endColumn: 1 }])).toHaveLength(4)
    expect(parseAreaA1('$B$3:D9')).toEqual({ startRow: 2, endRow: 8, startColumn: 1, endColumn: 3 })
    expect(a1(11, 27)).toBe('AB12')
  })

  it('the structure changes when a label, a period or the input layout changes', () => {
    const layout = [{ id: 's1', name: 'S', titleRow: 0, columns: [3, 4], headerRows: [1], periodRow: 1, referenceRows: [], rows: [{ budgetRow: 9, templateRow: 2, label: 'Rev', inputs: [true, true] }], totalRow: 3 }]
    const cells: Record<string, ICellData> = { '0,0': { v: 'Section: S' }, '1,0': { v: 'End' }, '1,1': { v: 46000 }, '1,2': { v: 46031 }, '2,0': { v: 'Rev' } }
    const read = (r: number, c: number) => cells[`${r},${c}`]
    const base = structureOf('b', 'Budget input', layout, read)
    cells['2,0'] = { v: 'Revenue' }
    expect(structureOf('b', 'Budget input', layout, read)).not.toBe(base)
    cells['2,0'] = { v: 'Rev' }
    cells['1,2'] = { v: 46032 }
    expect(structureOf('b', 'Budget input', layout, read)).not.toBe(base)
    cells['1,2'] = { v: 46031 }
    expect(structureOf('b', 'Budget input', [{ ...layout[0], rows: [{ ...layout[0].rows[0], inputs: [true, false] }] }], read)).not.toBe(base)
    expect(structureOf('b', 'Budget input', layout, read)).toBe(base)
  })
})

// ------------------------------------------------------------------ engine

const BOOK = { id: 'book', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Budget', rowCount: 80, columnCount: 30 } } } as Partial<IWorkbookData>
const L = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'

interface Ctx { engine: HeadlessEngine; injector: Injector; timelines: TimelineService; budgets: BudgetService; protection: ProtectionFeature; audit: AuditTrailStore }

async function setup(): Promise<Ctx> {
  const engine = createHeadlessEngine({ workbook: structuredClone(BOOK) })
  const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
  injector.get(IUniverInstanceService).focusUnit('book')
  const timelines = new TimelineService(injector)
  setTimelineService(timelines)
  timelines.store.subscribe(() => setTimelines(timelines.all()))
  const protection = new ProtectionFeature(injector, { activeUnitId: () => 'book', activeSheetId: () => 's1', selection: () => [], notify: () => {}, askRangePassword: () => {} })
  const audit = new AuditTrailStore(injector)
  let clock = Date.UTC(2026, 11, 16, 9)
  const budgets = new BudgetService(injector, { who: () => ({ name: 'Fiona' }), now: () => (clock += 60_000) })
  followBudgetSections(injector, budgets.store)
  await timelines.insert('book', { name: 'Plan', sheetId: 's1', anchor: { row: 0, column: 0 }, firstPeriodStart: '2027-01-01', periodicity: 'month', count: 12, fiscalYearEndMonth: 12 })
  const cells: Record<string, string | number> = {}
  const row = (line: number, label: string, value: (c: number) => string | number) => {
    cells[`A${line}`] = label
    for (let c = 1; c <= 12; c++) cells[`${L[c]}${line}`] = value(c)
  }
  row(9, 'Product A', (c) => 100 + c)
  row(10, 'Product B', (c) => 200 + c)
  row(11, 'Total revenue', (c) => `=SUM(${L[c]}9:${L[c]}10)`)
  row(13, 'Marketing', () => 50)
  row(14, 'Travel', () => 20)
  row(15, 'Total opex', (c) => `=SUM(${L[c]}13:${L[c]}14)`)
  row(17, 'Prior year revenue', (c) => 280 + c)
  await engine.set(cells)
  return { engine, injector, timelines, budgets, protection, audit }
}

const area = (r1: number, r2: number) => ({ startRow: r1 - 1, endRow: r2 - 1, startColumn: 1, endColumn: 12 })

async function withSections(ctx: Ctx) {
  await ctx.budgets.setUp('book', 'FY27 budget')
  const sales = await ctx.budgets.addSection('book', { name: 'Sales', owner: 'Alice', sheetId: 's1', area: area(9, 10), referenceRows: [16] })
  const opex = await ctx.budgets.addSection('book', { name: 'Opex', owner: 'Bob', sheetId: 's1', area: area(13, 14), due: '2027-01-15' })
  return { sales, opex }
}

/** A template file as an owner returns it: encoded, decoded, edited. */
async function roundTrip(workbook: IWorkbookData, format: 'sheet' | 'xlsx', edit?: (cells: Record<number, Record<number, ICellData>>) => void): Promise<Partial<IWorkbookData>> {
  const bytes = await encodeFile(format, workbook, { report: new FileReport() })
  const decoded = await decodeFile(`template.${format}`, bytes)
  const sheet = Object.values(decoded.sheets ?? {})[0]!
  edit?.(sheet.cellData as Record<number, Record<number, ICellData>>)
  return decoded
}

function findRow(cells: Record<number, Record<number, ICellData>>, label: string): number {
  for (const [r, columns] of Object.entries(cells)) if (columns[0]?.v === label) return Number(r)
  throw new Error(`no row ${label}`)
}

describe('budget collection (real engine)', () => {
  let ctx: Ctx | null = null
  afterEach(() => {
    ctx?.budgets.dispose()
    ctx?.timelines.dispose()
    ctx?.protection.dispose()
    ctx?.engine.dispose()
    ctx = null
    setTimelineService(null)
    setTimelines({})
  })

  it('sets up sections with a status sheet, as one undo step each', async () => {
    ctx = await setup()
    const { budgets, engine, injector } = ctx
    expect(budgets.sectionProblem('book', { name: 'X', owner: 'Y', sheetId: 's1', area: area(9, 10) })).toMatch(/Set up the budget/)
    await withSections(ctx)
    expect(budgets.sectionProblem('book', { name: 'X', owner: 'Y', sheetId: 's1', area: area(10, 11) })).toMatch(/overlaps the section “Sales”/)
    expect(budgets.sectionProblem('book', { name: 'X', owner: 'Y', sheetId: 's1', area: area(3, 4) })).toMatch(/below the timeline/)
    expect(budgets.sectionProblem('book', { name: 'X', owner: 'Y', sheetId: 's1', area: { ...area(20, 20), endColumn: 14 } })).toMatch(/period columns/)
    const status = budgets.budget('book')!.statusSheetId!
    const sheet = engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(status)!
    expect(sheet.getSheetName()).toBe('Budget Status')
    await engine.univerAPI.getFormula().onCalculationResultApplied()
    const rows = sheet.getRange(STATUS_FIRST_ROW, 0, 3, 9).getValues()
    expect(rows[0].slice(0, 4)).toEqual(['Sales', 'Alice', '', 'Not sent'])
    expect(rows[1].slice(0, 4)).toEqual(['Opex', 'Bob', '2027-01-15', 'Not sent'])
    expect(sheet.getRange(1, 1).getValue()).toBe('0 of 2 approved')
    // Totals are live formulas over the input rows (subtotal rows are not counted twice).
    expect(sheet.getRange(STATUS_FIRST_ROW, 8).getFormula()).toBe('=SUM(Budget!B9:M10)')
    expect(rows[0][8]).toBe(3600 + 78 * 2)
    expect(rows[2][8]).toBe(3600 + 156 + 840)
    await injector.get(ICommandService).executeCommand('univer.command.undo')
    expect(budgets.sections('book')).toHaveLength(1)
    expect(sheet.getRange(STATUS_FIRST_ROW + 1, 0).getValue()).toBe('Total')
  })

  it('templates hold only the owner’s sections, with protection and a manifest; a filled template merges as one undo step', async () => {
    ctx = await setup()
    const { budgets, engine, injector } = ctx
    const { sales, opex } = await withSections(ctx)
    const files = await budgets.createTemplates('book')
    expect(files.map((f) => f.owner)).toEqual(['Alice', 'Bob'])
    expect(budgets.sections('book').map((s) => s.status)).toEqual(['sent', 'sent'])
    const alice = files[0].workbook
    const cells = Object.values(alice.sheets)[0].cellData as Record<number, Record<number, ICellData>>
    const labels = Object.values(cells).map((r) => r[0]?.v).filter(Boolean)
    expect(labels).toContain('Product A')
    expect(labels).toContain('Reference: Prior year revenue')
    expect(labels).not.toContain('Marketing')
    const protection = JSON.parse(alice.resources!.find((r) => r.name === 'SHEET_EXCEL_PROTECTION_PLUGIN')!.data)
    const productRow = findRow(cells, 'Product A')
    expect(protection.sheets['budget-input'].unlocked).toContain(`B${productRow + 1}:M${productRow + 1}`)
    expect(cellAccess(protection.sheets['budget-input'], productRow, 3).editable).toBe(true)
    expect(cellAccess(protection.sheets['budget-input'], productRow, 0).editable).toBe(false)
    const manifest = JSON.parse(alice.resources!.find((r) => r.name === 'SHEET_FIN_BUDGETS_PLUGIN')!.data).items.manifest
    expect(manifest).toMatchObject({ budgetId: budgets.budget('book')!.id, owner: 'Alice', sectionIds: [sales.id] })
    expect(manifest.note).toMatch(/not a security boundary/)

    // Alice fills in Product A (and blanks one month of Product B), in the app's own file format.
    const returned = await roundTrip(alice, 'sheet', (c) => {
      const r = findRow(c, 'Product A')
      for (let col = 1; col <= 12; col++) c[r][col] = { ...c[r][col], v: 1000 + col, t: 2 }
      const b = findRow(c, 'Product B')
      c[b][3] = { s: c[b][3]?.s }
    })
    const check = await budgets.check('book', 'Alice.sheet', returned)
    expect(check.ok).toBe(true)
    expect(check.lockedEdits).toEqual([])
    expect(check.changes).toHaveLength(13)
    expect(check.changes[0]).toMatchObject({ label: 'Product A', old: 101, new: 1001, period: '2027-01-31' })
    await budgets.applySubmission('book', check, 'Alice.sheet')
    await engine.univerAPI.getFormula().onCalculationResultApplied()
    expect(engine.get('B9')).toBe(1001)
    expect(engine.get('D10')).toBeNull()
    expect(engine.get('B11')).toBe(1001 + 201)
    const sec = budgets.section('book', sales.id)!
    expect(sec.status).toBe('submitted')
    expect(sec.history).toHaveLength(1)
    expect(sec.history[0].values[0][0]).toBe(1001)
    // The input keeps its style.
    const fSheet = engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s1')!
    expect(fSheet.getRange('B9').getValue()).toBe(1001)
    // One undo step puts everything back.
    await injector.get(ICommandService).executeCommand('univer.command.undo')
    await engine.univerAPI.getFormula().onCalculationResultApplied()
    expect(engine.get('B9')).toBe(101)
    expect(engine.get('D10')).toBe(203)
    expect(budgets.section('book', sales.id)!.status).toBe('sent')
    await injector.get(ICommandService).executeCommand('univer.command.redo')
    // A re-submission replaces the values and adds to the history.
    const again = await budgets.check('book', 'Alice v2.sheet', await roundTrip(alice, 'sheet', (c) => {
      const r = findRow(c, 'Product A')
      c[r][1] = { ...c[r][1], v: 5, t: 2 }
    }))
    await budgets.applySubmission('book', again, 'Alice v2.sheet')
    expect(engine.get('B9')).toBe(5)
    expect(budgets.section('book', sales.id)!.history.map((h) => h.file)).toEqual(['Alice.sheet', 'Alice v2.sheet'])
    expect(budgets.section('book', opex.id)!.status).toBe('sent')
  })

  it('refuses another budget, unknown tokens, a changed manifest and a changed structure; reports edited locked cells and text inputs', async () => {
    ctx = await setup()
    const { budgets } = ctx
    await withSections(ctx)
    const [alice] = await budgets.createTemplates('book', ['Alice'])
    const manifestOf = (data: Partial<IWorkbookData>) => JSON.parse(data.resources!.find((r) => r.name === 'SHEET_FIN_BUDGETS_PLUGIN')!.data)
    const withManifest = (data: Partial<IWorkbookData>, change: (m: Record<string, unknown>) => void) => {
      const res = manifestOf(data)
      change(res.items.manifest)
      data.resources = data.resources!.map((r) => (r.name === 'SHEET_FIN_BUDGETS_PLUGIN' ? { ...r, data: JSON.stringify(res) } : r))
      return data
    }
    const other = withManifest(await roundTrip(alice.workbook, 'sheet'), (m) => { m.budgetId = newBudgetId(); m.budgetName = 'Other' })
    expect((await budgets.check('book', 'x.sheet', other)).refused).toMatch(/belongs to another budget \(“Other”\)/)
    const token = withManifest(await roundTrip(alice.workbook, 'sheet'), (m) => { m.token = newToken() })
    expect((await budgets.check('book', 'x.sheet', token)).refused).toMatch(/token is unknown/)
    const hash = withManifest(await roundTrip(alice.workbook, 'sheet'), (m) => { m.hash = 'b'.repeat(64) })
    expect((await budgets.check('book', 'x.sheet', hash)).refused).toMatch(/does not match the template/)
    const none = await roundTrip(alice.workbook, 'sheet')
    none.resources = []
    expect((await budgets.check('book', 'plain.sheet', none)).refused).toMatch(/no submission manifest/)
    const relabelled = await roundTrip(alice.workbook, 'sheet', (c) => {
      c[findRow(c, 'Product B')][0].v = 'Product C'
    })
    expect((await budgets.check('book', 'x.sheet', relabelled)).refused).toMatch(/structure was changed \(row \d+ should be “Product B” but is “Product C”\)/)
    const edited = await roundTrip(alice.workbook, 'sheet', (c) => {
      const ref = findRow(c, 'Reference: Prior year revenue')
      c[ref][2] = { ...c[ref][2], v: 999, t: 2 }
      c[findRow(c, 'Product A')][4] = { v: 'lots', t: 1 }
      ;(c[60] ??= {})[1] = { v: 'note to self', t: 1 }
    })
    const check = await budgets.check('book', 'x.sheet', edited)
    expect(check.ok).toBe(true)
    expect(check.lockedEdits.map(lockedEditText)).toEqual([expect.stringMatching(/^C\d+: 282 → 999$/), 'B61: empty → “note to self”'])
    expect(check.problems).toEqual([expect.stringMatching(/^E\d+ \(Product A, Sales\) holds “lots”, not a number; left as it was\.$/)])
    // A removed section refuses its files.
    const sales = budgets.sections('book')[0]
    await budgets.removeSection('book', sales.id)
    expect((await budgets.check('book', 'x.sheet', await roundTrip(alice.workbook, 'sheet'))).refused).toMatch(/no longer in this budget/)
  })

  it('an .xlsx template keeps its manifest and protection, and comes back', async () => {
    ctx = await setup()
    const { budgets } = ctx
    await withSections(ctx)
    const [, bob] = await budgets.createTemplates('book')
    const returned = await roundTrip(bob.workbook, 'xlsx', (c) => {
      const r = findRow(c, 'Travel')
      c[r][5] = { ...c[r][5], v: 33, t: 2 }
    })
    const check = await budgets.check('book', 'Bob.xlsx', returned)
    expect(check.refused).toBeUndefined()
    expect(check.lockedEdits).toEqual([])
    expect(check.changes).toEqual([expect.objectContaining({ label: 'Travel', old: 20, new: 33 })])
  })

  it('approves, rejects with a comment, locks with protection, and logs to the audit trail', async () => {
    ctx = await setup()
    const { budgets, engine, audit, protection } = ctx
    const { sales, opex } = await withSections(ctx)
    audit.set('book', 'settings', { ...emptySettings(), tracking: true })
    const [alice, bob] = await budgets.createTemplates('book')
    for (const file of [alice, bob]) await budgets.applySubmission('book', await budgets.check('book', `${file.owner}.sheet`, await roundTrip(file.workbook, 'sheet')), `${file.owner}.sheet`)
    await expect(budgets.lock('book', sales.id)).rejects.toThrow(/once it is approved/)
    await budgets.approve('book', sales.id)
    await expect(budgets.reject('book', opex.id, '  ')).rejects.toThrow(/Say why/)
    await budgets.reject('book', opex.id, 'Travel looks high')
    expect(budgets.section('book', opex.id)).toMatchObject({ status: 'rejected', comment: 'Rejected by Fiona: Travel looks high' })
    const status = engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(budgets.budget('book')!.statusSheetId!)!
    expect(status.getRange(1, 1).getValue()).toBe('1 of 2 approved')
    await budgets.lock('book', sales.id)
    const sheet = protection.sheet('book', 's1')
    expect(sheet.attrs).not.toBeNull()
    expect(cellAccess(sheet, 8, 1).editable).toBe(false)
    expect(cellAccess(sheet, 9, 12).editable).toBe(false)
    expect(cellAccess(sheet, 12, 1).editable).toBe(true)
    expect(cellAccess(sheet, 8, 13).editable).toBe(true)
    expect(budgets.section('book', sales.id)!.locked?.by.name).toBe('Fiona')
    // A locked section takes no submission.
    expect((await budgets.check('book', 'a.sheet', await roundTrip(alice.workbook, 'sheet'))).refused).toMatch(/is locked/)
    const log = Object.values(audit.get('book').edits).map((e) => e.reason)
    expect(log).toEqual([
      expect.stringMatching(/“Sales” \(Alice\) approved by Fiona/),
      expect.stringMatching(/“Opex” \(Bob\) rejected by Fiona: Travel looks high/),
      expect.stringMatching(/“Sales” \(Alice\) locked by Fiona/),
    ])
    await budgets.unlock('book', sales.id)
    expect(protection.sheet('book', 's1').attrs).toBeNull()
    expect(budgets.budget('book')!.managed ?? {}).toEqual({})
    // Undo of the unlock brings the protection back.
    await engine.univerAPI.undo()
    expect(protection.sheet('book', 's1').attrs).not.toBeNull()
  })

  it('sections and issued templates follow inserted rows; a file made before still lands in the right cells', async () => {
    ctx = await setup()
    const { budgets, engine, injector } = ctx
    const { sales } = await withSections(ctx)
    const [alice] = await budgets.createTemplates('book', ['Alice'])
    // Two rows inserted above the Sales section (rows 8–9).
    await injector.get(ICommandService).executeCommand('sheet.command.insert-row', { unitId: 'book', subUnitId: 's1', direction: 0, range: { startRow: 7, endRow: 8, startColumn: 0, endColumn: 29 } })
    expect(budgets.section('book', sales.id)!.area).toMatchObject({ startRow: 10, endRow: 11 })
    expect(budgets.section('book', sales.id)!.referenceRows).toEqual([18])
    const check = await budgets.check('book', 'a.sheet', await roundTrip(alice.workbook, 'sheet', (c) => {
      const r = findRow(c, 'Product A')
      c[r][1] = { ...c[r][1], v: 77, t: 2 }
    }))
    expect(check.changes).toEqual([expect.objectContaining({ row: 10, column: 1, old: 101, new: 77 })])
    await budgets.applySubmission('book', check, 'a.sheet')
    expect(engine.get('B11')).toBe(77)
    // Undo of the insert puts the section back where it was.
    await injector.get(ICommandService).executeCommand('univer.command.undo')
    await injector.get(ICommandService).executeCommand('univer.command.undo')
    expect(budgets.section('book', sales.id)!.area).toMatchObject({ startRow: 8, endRow: 9 })
  })

  it('a budget with its status sheet checks clean (integrity)', async () => {
    ctx = await setup()
    const { injector, budgets } = ctx
    const before = runIntegrity(readIntegrityView(injector, 'book')!).findings.length
    await withSections(ctx)
    const files = await budgets.createTemplates('book')
    await budgets.applySubmission('book', await budgets.check('book', 'a.sheet', await roundTrip(files[0].workbook, 'sheet')), 'a.sheet')
    await budgets.approve('book', budgets.sections('book')[0].id)
    await ctx.engine.univerAPI.getFormula().onCalculationResultApplied()
    const findings = runIntegrity(readIntegrityView(injector, 'book')!).findings
    expect(findings.map((f) => `${f.rule}: ${f.message}`)).toHaveLength(before)
  })

  it('checks files without a live workbook (pure check)', async () => {
    const view: BudgetView = { budget: null, sections: new Map(), issued: new Map(), current: () => null }
    const file: ReturnedFile = { name: 'x', manifest: undefined, sheet: () => null }
    expect((await checkSubmission(file, view)).refused).toMatch(/no budget/)
  })
})
