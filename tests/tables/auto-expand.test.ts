import type { ICellData, Injector } from '@univerjs/presets'
import { ICommandService, IUniverInstanceService, LocaleType, createUniver, mergeLocales } from '@univerjs/presets'
import { UniverFormulaEnginePlugin } from '@univerjs/engine-formula'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import { UniverSheetsFormulaPlugin } from '@univerjs/sheets-formula'
import { TableManager, UniverSheetsTablePlugin } from '@univerjs/sheets-table'
import sheetsEnUS from '@univerjs/sheets/locale/en-US'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { formulaFunctions, installFormulaExtensions } from '../../src/functions'
import { TablesController } from '../../src/tables/controller'
import { NotebookStore } from '../../src/notebook/store'
import { newBlock, newNotebook } from '../../src/notebook/model'
import { setUiSettings } from '../../src/app/ui-settings'
import { planAutoExpand, newColumnName } from '../../src/tables/auto-expand'
import type { TableLayout } from '../../src/tables/layout'
import { setTableLayout, tableLayout } from '../../src/tables/layout'

import '@univerjs/sheets/facade'
import '@univerjs/engine-formula/facade'
import '@univerjs/sheets-formula/facade'

/**
 * AutoExpand against Univer's real table plugin, headless, and notebook references
 * following table and column renames.
 */
describe('table AutoExpand and table renames in notebooks', () => {
  let univerAPI: ReturnType<typeof createUniver>['univerAPI']
  let injector: Injector
  let controller: TablesController
  const tick = (ms = 0) => new Promise((resolve) => setTimeout(resolve, ms))
  const settle = async () => {
    await tick(5)
    await Promise.race([univerAPI.getFormula().onCalculationResultApplied(), tick(500)])
    await tick(5)
  }
  const cell = (address: string): ICellData | null => {
    const sheet = univerAPI.getActiveWorkbook()!.getActiveSheet()
    const { startRow, startColumn } = sheet.getRange(address).getRange()
    return sheet.getSheet().getCellRaw(startRow, startColumn) ?? null
  }
  const type = async (address: string, value: string | number) => {
    const sheet = univerAPI.getActiveWorkbook()!.getActiveSheet()
    const { startRow, startColumn } = sheet.getRange(address).getRange()
    const isFormula = typeof value === 'string' && value.startsWith('=')
    await injector.get(ICommandService).executeCommand('sheet.command.set-range-values', {
      unitId: 'book',
      subUnitId: 's1',
      range: { startRow, endRow: startRow, startColumn, endColumn: startColumn },
      value: isFormula ? { f: value } : { v: value },
    })
    await settle()
  }

  beforeEach(async () => {
    ;({ univerAPI } = createUniver({
      locale: LocaleType.EN_US,
      locales: { [LocaleType.EN_US]: mergeLocales(sheetsEnUS) },
      presets: [],
      plugins: [UniverSheetsPlugin, [UniverFormulaEnginePlugin, { function: formulaFunctions() }], UniverSheetsFormulaPlugin, UniverSheetsTablePlugin],
    }))
    installFormulaExtensions({ univerAPI, thread: 'worker' })
    injector = (univerAPI as unknown as { _injector: Injector })._injector
    const cellData: Record<number, Record<number, ICellData>> = {
      0: { 0: { v: 'Item' }, 1: { v: 'Qty' }, 2: { v: 'Price' }, 3: { v: 'Total' } },
      1: { 0: { v: 'a' }, 1: { v: 2 }, 2: { v: 10 } },
      2: { 0: { v: 'b' }, 1: { v: 3 }, 2: { v: 20 } },
      3: { 0: { v: 'c' }, 1: { v: 4 }, 2: { v: 30 } },
      6: { 0: { f: '=SUM(Orders[Qty])' }, 1: { f: '=orders[[#Totals],[Qty]]' } },
    }
    univerAPI.createWorkbook({ id: 'book', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 100, columnCount: 20, cellData } } })
    injector.get(IUniverInstanceService).focusUnit('book')
    controller = new TablesController(injector, univerAPI)
    await injector.get(ICommandService).executeCommand('sheet.command.add-table', { unitId: 'book', subUnitId: 's1', name: 'Orders', range: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 3 } })
    await settle()
  })

  afterEach(() => {
    setUiSettings({ tableAutoExpand: true })
    controller.dispose()
    univerAPI.dispose()
    setTableLayout({ tables: [], sheets: {} })
  })

  const range = () => tableLayout().tables[0].range
  const commands = () => injector.get(ICommandService)
  const undo = async () => {
    await commands().executeCommand('univer.command.undo')
    await tick(20)
    await settle()
  }

  it('grows the table when a value is typed right below it, and fills calculated columns', async () => {
    await type('D2', '=[@Qty]*[@Price]')
    await tick(20)
    await settle()
    await type('B5', 5)
    await tick(30)
    await settle()
    expect(range()).toMatchObject({ startRow: 0, endRow: 4, startColumn: 0, endColumn: 3 })
    expect(cell('D5')?.f).toBe('=[@Qty]*[@Price]')
    expect(controller.expansion).toMatchObject({ side: 'below', row: 4, column: 1 })
    expect(cell('A7')?.v).toBe(14)
    // Ctrl+Z: the fill, then the edit and the resize together.
    await undo()
    expect(cell('D5')?.f ?? null).toBeNull()
    expect(range().endRow).toBe(4)
    await undo()
    expect(range().endRow).toBe(3)
    expect(cell('B5')?.v ?? null).toBeNull()
  })

  it('"Undo table expansion" shrinks the table back and keeps the value', async () => {
    await type('D2', '=[@Qty]*[@Price]')
    await tick(20)
    await settle()
    await type('B5', 5)
    await tick(30)
    await settle()
    expect(await commands().executeCommand('tables.command.undo-expansion')).toBe(true)
    await tick(20)
    await settle()
    expect(range().endRow).toBe(3)
    expect(cell('B5')?.v).toBe(5)
    expect(cell('D5')?.f ?? null).toBeNull()
    expect(controller.expansion).toBeNull()
    // It is an undo step of its own: Ctrl+Z brings the expansion back.
    await undo()
    expect(range().endRow).toBe(4)
  })

  it('grows the table to the right, naming the new column', async () => {
    await type('E1', 'Notes')
    await tick(20)
    await settle()
    expect(range().endColumn).toBe(4)
    expect(tableLayout().tables[0].columns).toEqual(['Item', 'Qty', 'Price', 'Total', 'Notes'])
    await undo()
    expect(range().endColumn).toBe(3)
    await type('E3', 'x')
    await tick(20)
    await settle()
    expect(range().endColumn).toBe(4)
    expect(cell('E1')?.v).toBe('Column5')
    expect(tableLayout().tables[0].columns[4]).toBe('Column5')
    expect(await commands().executeCommand('tables.command.undo-expansion')).toBe(true)
    await tick(20)
    expect(range().endColumn).toBe(3)
    expect(cell('E1')?.v ?? null).toBeNull()
    expect(cell('E3')?.v).toBe('x')
  })

  it('keeps column order and names when a table away from column A grows and shrinks on the right', async () => {
    await type('C10', 'Name')
    await type('D10', 'Score')
    await type('C11', 'x')
    await type('D11', 1)
    await commands().executeCommand('sheet.command.add-table', { unitId: 'book', subUnitId: 's1', name: 'Scores', range: { startRow: 9, endRow: 10, startColumn: 2, endColumn: 3 } })
    await settle()
    const scores = () => tableLayout().tables.find((t) => t.name === 'Scores')!
    await type('E10', 'Grade')
    await tick(20)
    expect(scores().columns).toEqual(['Name', 'Score', 'Grade'])
    await undo()
    expect(scores().columns).toEqual(['Name', 'Score'])
    expect(scores().range.endColumn).toBe(3)
  })

  it('does not grow across a blank row, or when the setting is off', async () => {
    await type('B6', 5)
    expect(range().endRow).toBe(3)
    setUiSettings({ tableAutoExpand: false })
    await type('B5', 5)
    expect(range().endRow).toBe(3)
    expect(controller.expansion).toBeNull()
  })

  it('notebook references follow a renamed table and a renamed column, with undo', async () => {
    const store = new NotebookStore(injector)
    try {
      const notebook = newNotebook('N', [newBlock('range', { ref: 'Orders[Qty]' }), newBlock('text', { text: 'Total {{=SUM(Orders[Qty])}}' })])
      store.set('book', notebook.id, notebook, { undoable: false })
      const refs = () => store.get('book').notebooks[0].blocks.map((b) => (b.type === 'range' ? b.ref : b.type === 'text' ? b.text : ''))
      await commands().executeCommand('sheet.command.set-table-config', { unitId: 'book', tableId: tableLayout().tables[0].id, name: 'Sales' })
      await settle()
      expect(refs()).toEqual(['Sales[Qty]', 'Total {{=SUM(Sales[Qty])}}'])
      await type('B1', 'Units')
      await tick(20)
      expect(refs()).toEqual(['Sales[Units]', 'Total {{=SUM(Sales[Units])}}'])
      await undo()
      expect(refs()).toEqual(['Sales[Qty]', 'Total {{=SUM(Sales[Qty])}}'])
      await undo()
      expect(refs()).toEqual(['Orders[Qty]', 'Total {{=SUM(Orders[Qty])}}'])
    } finally {
      store.dispose()
    }
  })
})

describe('AutoExpand rules', () => {
  const table = (patch: Partial<TableLayout> = {}): TableLayout => ({
    unitId: 'b', sheetId: 's1', id: 't1', name: 'T1', sheetName: 'Sheet1', hasHeader: true, totalsRowCount: 0,
    range: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 2 }, columns: ['A', 'B', 'C'], ...patch,
  })

  it('expands below and to the right only next to the table', () => {
    expect(planAutoExpand([table()], 's1', 4, 1, true)).toMatchObject({ side: 'below', newRange: { endRow: 4 } })
    expect(planAutoExpand([table()], 's1', 2, 3, true)).toMatchObject({ side: 'right', newRange: { endColumn: 3 } })
    expect(planAutoExpand([table()], 's1', 0, 3, true)).toMatchObject({ side: 'right' })
    expect(planAutoExpand([table()], 's1', 4, 1, false)).toBeNull()
    expect(planAutoExpand([table()], 's1', 5, 1, true)).toBeNull()
    expect(planAutoExpand([table()], 's1', 4, 3, true)).toBeNull()
    expect(planAutoExpand([table()], 's1', 2, 4, true)).toBeNull()
    expect(planAutoExpand([table()], 's2', 4, 1, true)).toBeNull()
    expect(planAutoExpand([table()], 's1', 2, 1, true)).toBeNull()
  })

  it('does not expand below a table with a totals row, nor below that row', () => {
    const withTotals = table({ totalsRowCount: 1 })
    expect(planAutoExpand([withTotals], 's1', 4, 1, true)).toBeNull()
    expect(planAutoExpand([withTotals], 's1', 5, 1, true)).toBeNull()
    expect(planAutoExpand([withTotals], 's1', 4, 3, true)).toMatchObject({ side: 'right' })
  })

  it('does not expand into another table', () => {
    const other = table({ id: 't2', name: 'T2', range: { startRow: 4, endRow: 8, startColumn: 1, endColumn: 2 } })
    expect(planAutoExpand([table(), other], 's1', 4, 1, true)).toBeNull()
    // The cell itself is free, but the new row would run into T2.
    expect(planAutoExpand([table(), other], 's1', 4, 0, true)).toBeNull()
    const right = table({ id: 't3', name: 'T3', range: { startRow: 2, endRow: 6, startColumn: 3, endColumn: 4 } })
    expect(planAutoExpand([table(), right], 's1', 0, 3, true)).toBeNull()
  })

  it('names new columns', () => {
    expect(newColumnName(['A', 'B', 'C'])).toBe('Column4')
    expect(newColumnName(['A', 'Column2'])).toBe('Column3')
    expect(newColumnName(['Column3', 'X'])).toBe('Column4')
  })
})
