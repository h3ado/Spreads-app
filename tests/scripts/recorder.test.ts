import type { Injector } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { generateMacro } from '../../src/scripts/macro-code'
import { MacroRecorder } from '../../src/scripts/recorder'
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
    workbook: { id: 'wb', sheetOrder: ['s1', 's2'], sheets: { s1: { id: 's1', name: 'Data', rowCount: 100, columnCount: 20 }, s2: { id: 's2', name: 'Other', rowCount: 100, columnCount: 20 } } },
  })
  const api = engine.univerAPI
  const injector = (api as unknown as { _injector: Injector })._injector
  const recorder = new MacroRecorder(injector)
  const exec = (id: string, params?: object) => api.executeCommand(id, params)
  return { api, injector, recorder, exec }
}

const r = (startRow: number, startColumn: number, endRow = startRow, endColumn = startColumn) => ({ startRow, endRow, startColumn, endColumn })

describe('macro recorder', () => {
  it('records typed values and formulas, styles and structure as API calls', async () => {
    const { recorder, exec } = setup()
    recorder.begin()
    await exec('sheet.command.set-range-values', { unitId: 'wb', subUnitId: 's1', range: r(0, 0), value: { v: 'Total' } })
    await exec('sheet.command.set-range-values', { unitId: 'wb', subUnitId: 's1', range: r(1, 1), value: { f: '=SUM(1,2)' } })
    await exec('sheet.command.set-range-values', { unitId: 'wb', subUnitId: 's1', range: r(2, 0, 3, 1), value: [[{ v: 1 }, { v: 2 }], [{ v: 3 }, { v: 4 }]] })
    await exec('sheet.command.set-style', { unitId: 'wb', subUnitId: 's1', range: r(0, 0, 0, 1), style: { type: 'bl', value: 1 } })
    await exec('sheet.command.set-style', { unitId: 'wb', subUnitId: 's1', range: r(0, 0), style: { type: 'bg', value: { rgb: '#ffff00' } } })
    await exec('sheet.command.insert-row', { unitId: 'wb', subUnitId: 's1', range: r(4, 0, 5, 19), direction: 0 })
    await exec('sheet.command.remove-col-by-range', { unitId: 'wb', subUnitId: 's1', range: r(0, 3, 99, 3) })
    await exec('sheet.command.set-worksheet-name', { unitId: 'wb', subUnitId: 's2', name: 'Renamed' })
    await exec('sheet.command.set-range-values', { unitId: 'wb', subUnitId: 's2', range: r(0, 0), value: { v: "it's" } })
    const code = recorder.end('Macro1')!
    const body = code.split('\n').filter((line) => line.startsWith('  ')).map((line) => line.trim())
    expect(body).toEqual([
      'const sheet = workbook.getActiveWorksheet()',
      "await sheet.getRange('A1').setValue('Total')",
      "await sheet.getRange('B2').setFormula('=SUM(1,2)')",
      'await sheet.getRange(\'A3:B4\').setValues([[1, 2], [3, 4]])',
      "await sheet.getRange('A1:B1').setFormat({ bold: true })",
      "await sheet.getRange('A1').setFormat({ fill: '#ffff00' })",
      'await sheet.insertRows(5, 2)',
      "await sheet.deleteColumns('D')",
      "const sheet2 = workbook.getWorksheet('Other')",
      "await sheet2.setName('Renamed')",
      "await sheet2.getRange('A1').setValue('it\\'s')",
    ])
  })

  it('records the innermost known command of a wrapper once, and unknown commands as comments', async () => {
    const { recorder, exec, api, injector } = setup()
    // A ribbon-style wrapper (like Bold -> set-range-bold) that runs set-style inside.
    const commands = injector.get(ICommandService)
    commands.registerCommand({
      id: 'test.command.make-bold',
      type: CommandType.COMMAND,
      handler: async () => commands.executeCommand('sheet.command.set-style', { unitId: 'wb', subUnitId: 's1', style: { type: 'bl', value: 1 } }),
    })
    api.getActiveWorkbook()!.getActiveSheet().getRange('B2:C3').activate()
    recorder.begin()
    await exec('test.command.make-bold')
    await exec('sheet.command.toggle-gridlines')
    await exec('sheet.command.set-border-position', { value: 'all' })
    const code = recorder.end('M')!
    expect(code).toContain("await sheet.getRange('B2:C3').setFormat({ bold: true })")
    expect(code.match(/setFormat/g)).toHaveLength(1)
    expect(code).toContain('// not recorded: sheet.command.set-border-position')
    expect(code).not.toContain('toggle-gridlines')
  })

  it('records sheets added during recording and uses them later', async () => {
    const { recorder, exec } = setup()
    recorder.begin()
    await exec('sheet.command.insert-sheet', { unitId: 'wb', index: 2, sheet: { name: 'Report' } })
    const code = recorder.end('M')!
    expect(code).toContain("const sheet2 = workbook.addWorksheet('Report')")
  })

  it('writes relative references from the active cell', async () => {
    const { recorder, exec, api } = setup()
    api.getActiveWorkbook()!.getActiveSheet().getRange('B2').activate()
    recorder.begin({ relative: true })
    await exec('sheet.command.set-range-values', { unitId: 'wb', subUnitId: 's1', range: r(1, 1), value: { v: 'here' } })
    await exec('sheet.command.set-range-values', { unitId: 'wb', subUnitId: 's1', range: r(2, 1, 3, 2), value: [[{ v: 1 }, { v: 2 }], [{ v: 3 }, { v: 4 }]] })
    const code = recorder.end('Rel')!
    expect(code).toContain('const origin = workbook.getActiveCell()')
    expect(code).toContain("await origin.setValue('here')")
    expect(code).toContain('await origin.getOffsetRange(1, 0).getResizedRange(1, 1).setValues([[1, 2], [3, 4]])')
  })

  it('produces a script that replays the recording', async () => {
    const { recorder, exec, api, injector } = setup()
    recorder.begin()
    await exec('sheet.command.set-range-values', { unitId: 'wb', subUnitId: 's1', range: r(0, 0), value: { v: 'Replayed' } })
    await exec('sheet.command.set-style', { unitId: 'wb', subUnitId: 's1', range: r(0, 0), style: { type: 'it', value: 1 } })
    const code = recorder.end('Replay')!
    // Undo the recorded edits by hand, then run the macro.
    const sheet = api.getActiveWorkbook()!.getSheetBySheetId('s1')!
    sheet.getRange('A1').setValue('').setFontStyle('normal')
    const runner = new ScriptRunner(api, () => vmWorker(), injector)
    const outcome = await runner.run({ unitId: 'wb', name: 'Replay', source: code }).done
    expect(outcome.ok).toBe(true)
    expect(sheet.getRange('A1').getValue()).toBe('Replayed')
    expect(sheet.getSheet().getCellStyle(0, 0)?.it).toBe(1)
  })
})

describe('macro code', () => {
  it('says when nothing was recorded', () => {
    expect(generateMacro([], { name: 'Empty', startSheet: { id: 's', name: 'S' }, date: new Date('2026-12-10') })).toContain('// Nothing was recorded.')
  })
  it('spreads long value tables over lines', () => {
    const rows = Array.from({ length: 6 }, (_, i) => ['A long label number ' + i, i])
    const code = generateMacro([{ t: 'values', sheet: { id: 's', name: 'S' }, range: r(0, 0, 5, 1), rows }], { name: 'M', startSheet: { id: 's', name: 'S' } })
    expect(code).toContain("setValues([\n      ['A long label number 0', 0],")
  })
})
