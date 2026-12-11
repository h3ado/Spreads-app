import type { Injector } from '@univerjs/presets'
import { IUndoRedoService, IUniverInstanceService } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { ScriptRunner } from '../../src/scripts/runner'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { vmWorker } from './helpers'

let engine: HeadlessEngine | null = null
afterEach(() => {
  engine?.dispose()
  engine = null
})

function setup() {
  engine = createHeadlessEngine({
    workbook: {
      id: 'wb',
      sheetOrder: ['s1', 's2'],
      sheets: {
        s1: { id: 's1', name: 'Data', rowCount: 100, columnCount: 20, cellData: { 0: { 0: { v: 'Item' }, 1: { v: 'Qty' } }, 1: { 0: { v: 'Apple' }, 1: { v: 3 } }, 2: { 0: { v: 'Pear' }, 1: { v: 5 } } } },
        s2: { id: 's2', name: 'Other', rowCount: 100, columnCount: 20 },
      },
    },
  })
  const api = engine.univerAPI
  const injector = (api as unknown as { _injector: Injector })._injector
  const runner = new ScriptRunner(api, () => vmWorker(), injector)
  const run = async (source: string, extra: { timeoutMs?: number } = {}) => {
    const output: string[] = []
    const outcome = await runner.run({ unitId: 'wb', name: 'Test', source, onConsole: (level, text) => output.push(`${level}: ${text}`), ...extra }).done
    return { outcome, output }
  }
  const sheet = (name: string) => api.getActiveWorkbook()!.getSheetByName(name)!
  return { api, injector, runner, run, sheet, engine: engine! }
}

describe('workbook script API', () => {
  it('reads values, formulas, the used range and the address', async () => {
    const { run, engine: e } = setup()
    await e.set({ C2: '=B2*2' })
    const { outcome, output } = await run(`
      const sheet = workbook.getActiveWorksheet()
      console.log(await sheet.getName())
      console.log(await sheet.getUsedRange().getAddress())
      console.log(await sheet.getRange('A1:B3').getValues())
      console.log(await sheet.getRange('C2').getFormula(), await sheet.getRange('C2').getValue())
      console.log(await workbook.getWorksheets().then((all) => Promise.all(all.map((s) => s.getName()))))
    `)
    expect(outcome.ok).toBe(true)
    expect(output).toEqual([
      'log: Data',
      'log: Data!A1:C3',
      'log: [["Item","Qty"],["Apple",3],["Pear",5]]',
      'log: =B2*2 6',
      'log: ["Data","Other"]',
    ])
  })

  it('writes values and formulas, and recalculates', async () => {
    const { run, engine: e } = setup()
    const { outcome } = await run(`
      async function main(workbook) {
        const sheet = workbook.getWorksheet('Data')
        sheet.getRange('A4:B4').setValues([['Plum', 7]])
        await sheet.getRange('B5').setFormula('=SUM(B2:B4)')
        await workbook.calculate()
        return await sheet.getRange('B5').getValue()
      }
    `)
    expect(outcome).toMatchObject({ ok: true, result: '15' })
    expect(e.get('A4')).toBe('Plum')
    expect(e.get('B5')).toBe(15)
  })

  it('formats cells and reads the format back', async () => {
    const { run } = setup()
    const { outcome, output } = await run(`
      const r = workbook.getActiveWorksheet().getRange('A1:B1')
      await r.setFormat({ bold: true, italic: true, fill: '#ffff00', fontColor: '#ff0000', horizontalAlignment: 'center' })
      const f = await r.getFormat()
      console.log(f.bold, f.italic, f.fill, f.fontColor, f.horizontalAlignment)
    `)
    expect(outcome.ok).toBe(true)
    expect(output).toEqual(['log: true true #ffff00 #ff0000 center'])
  })

  it('adds, renames and deletes worksheets, and inserts rows', async () => {
    const { run, api, sheet } = setup()
    const { outcome } = await run(`
      const added = workbook.addWorksheet('Report')
      await added.getRange('A1').setValue('made by a script')
      await added.setName('Summary')
      await workbook.getWorksheet('Other').delete()
      await workbook.getWorksheet('Data').insertRows(2, 1)
    `)
    expect(outcome.ok).toBe(true)
    const names = api.getActiveWorkbook()!.getSheets().map((s) => s.getSheetName())
    expect(names).toEqual(['Data', 'Summary'])
    expect(sheet('Summary').getRange('A1').getValue()).toBe('made by a script')
    expect(sheet('Data').getRange('A3').getValue()).toBe('Apple')
    // The active sheet stays where the user was.
    expect(api.getActiveWorkbook()!.getActiveSheet().getSheetName()).toBe('Data')
  })

  it('makes every change of one run a single undo step', async () => {
    const { run, api, injector, sheet } = setup()
    const undo = injector.get(IUndoRedoService)
    const before = undo.getUndoRedoStatus('wb').undos
    const { outcome } = await run(`
      const s = workbook.getActiveWorksheet()
      for (let i = 1; i <= 5; i++) await s.getRange('D' + i).setValue(i)
      await s.getRange('E1').setFormat({ bold: true })
      await workbook.addWorksheet('Extra').getRange('A1').setValue('x')
    `)
    expect(outcome.ok).toBe(true)
    expect(undo.getUndoRedoStatus('wb').undos).toBe(before + 1)
    expect(sheet('Data').getRange('D5').getValue()).toBe(5)
    // Undo acts on the focused workbook; headless, nothing is focused until told.
    injector.get(IUniverInstanceService).focusUnit('wb')
    await api.undo()
    expect(sheet('Data').getRange('D1').getValue()).toBe(null)
    expect(sheet('Data').getRange('D5').getValue()).toBe(null)
    expect(api.getActiveWorkbook()!.getSheetByName('Extra')).toBeFalsy()
    await api.redo()
    expect(sheet('Data').getRange('D5').getValue()).toBe(5)
  })

  it('reports API errors with the line of the failing call', async () => {
    const { run } = setup()
    const { outcome } = await run(`const s = workbook.getActiveWorksheet()
await s.getRange('A1').setValue(1)
await s.getRange('A1:B2').setValues([[1]])
await s.getRange('A2').setValue(2)`)
    expect(outcome.ok).toBe(false)
    if (outcome.ok) return
    expect(outcome.error.message).toMatch(/1×1 but Data!A1:B2 is 2×2/)
    expect(outcome.error.line).toBe(3)
  })

  it('fails a run when a write it did not await failed', async () => {
    const { run } = setup()
    const { outcome } = await run(`workbook.getWorksheet('Nope').getRange('A1').setValue(1)`)
    expect(outcome.ok).toBe(false)
    if (!outcome.ok) expect(outcome.error.message).toMatch(/no worksheet named "Nope"/)
  })

  it('lets a script catch an API error and go on', async () => {
    const { run, sheet } = setup()
    const { outcome } = await run(`
      try { await workbook.getWorksheet('Nope').getName() } catch (e) { console.log('caught') }
      await workbook.getActiveWorksheet().getRange('F1').setValue('after')
    `)
    expect(outcome.ok).toBe(true)
    expect(sheet('Data').getRange('F1').getValue()).toBe('after')
  })

  it('reports script errors with line numbers', async () => {
    const { run } = setup()
    const { outcome } = await run(`const a = 1
const b = 2
null.boom()`)
    expect(outcome.ok).toBe(false)
    if (!outcome.ok) {
      expect(outcome.error.line).toBe(3)
      expect(outcome.error.message).toMatch(/null/)
    }
  })

  it('reports syntax errors', async () => {
    const { run } = setup()
    const { outcome } = await run('const = 1')
    expect(outcome.ok).toBe(false)
    if (!outcome.ok) expect(outcome.error.message).toMatch(/^Syntax error/)
  })
})
