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
import { setTableLayout, tableLayout } from '../../src/tables/layout'

import '@univerjs/sheets/facade'
import '@univerjs/engine-formula/facade'
import '@univerjs/sheets-formula/facade'

/**
 * The UI-thread controller against Univer's real table plugin, headless: renames
 * through Univer's own table command, column renames by typing a header, calculated
 * columns and their undo.
 */
describe('tables controller', () => {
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
    controller.dispose()
    univerAPI.dispose()
    setTableLayout({ tables: [], sheets: {} })
  })

  it('keeps the layout in step with Univer and recalculates', async () => {
    expect(tableLayout().tables.map((table) => [table.name, table.sheetName, table.columns])).toEqual([['Orders', 'Sheet1', ['Item', 'Qty', 'Price', 'Total']]])
    await settle()
    expect(cell('A7')?.v).toBe(9)
  })

  it('fills a typed formula down the empty column, and undo takes back only the fill', async () => {
    await type('D2', '=[@Qty]*[@Price]')
    await tick(20)
    await settle()
    expect([cell('D2')?.f, cell('D3')?.f, cell('D4')?.f]).toEqual(['=[@Qty]*[@Price]', '=[@Qty]*[@Price]', '=[@Qty]*[@Price]'])
    expect([cell('D2')?.v, cell('D3')?.v, cell('D4')?.v]).toEqual([20, 60, 120])
    const column = injector.get(TableManager).getTableById('book', tableLayout().tables[0].id)!.getTableColumnByIndex(3)!
    expect((column.getMeta() as Record<string, unknown>).calculatedColumnFormula).toBe('=[@Qty]*[@Price]')
    // Ctrl+Z once: the fill goes, the typed cell stays.
    await injector.get(ICommandService).executeCommand('univer.command.undo')
    await settle()
    expect(cell('D2')?.f).toBe('=[@Qty]*[@Price]')
    expect(cell('D3')?.f ?? null).toBeNull()
  })

  it('fills A1 formulas row by row and leaves a column of other values alone', async () => {
    await type('D2', '=B2*C2')
    await tick(20)
    await settle()
    expect([cell('D3')?.f, cell('D4')?.f]).toEqual(['=B3*C3', '=B4*C4'])
    await type('A3', '=1')
    await tick(20)
    // Column A holds text: no fill.
    expect(cell('A2')?.v).toBe('a')
    expect(cell('A2')?.f ?? null).toBeNull()
  })

  it('rewrites formulas when the table is renamed (one undo step)', async () => {
    await type('D2', '=Orders[@Qty]')
    await tick(20)
    const tableId = tableLayout().tables[0].id
    await injector.get(ICommandService).executeCommand('sheet.command.set-table-config', { unitId: 'book', tableId, name: 'Sales' })
    await settle()
    expect(cell('A7')?.f).toBe('=SUM(Sales[Qty])')
    expect(cell('B7')?.f).toBe('=Sales[[#Totals],[Qty]]')
    expect(cell('D2')?.f).toBe('=Sales[@Qty]')
    expect(cell('A7')?.v).toBe(9)
    await injector.get(ICommandService).executeCommand('univer.command.undo')
    await settle()
    expect(cell('A7')?.f).toBe('=SUM(Orders[Qty])')
    expect(cell('B7')?.f).toBe('=orders[[#Totals],[Qty]]')
  })

  it('renames a column when its header is typed over, and the formulas with it', async () => {
    await type('D2', '=[@Qty]*[@Price]')
    await tick(20)
    await settle()
    await type('B1', 'Units')
    await tick(20)
    await settle()
    expect(tableLayout().tables[0].columns).toEqual(['Item', 'Units', 'Price', 'Total'])
    expect(cell('A7')?.f).toBe('=SUM(Orders[Units])')
    expect([cell('D2')?.f, cell('D4')?.f]).toEqual(['=[@Units]*[@Price]', '=[@Units]*[@Price]'])
    expect(cell('A7')?.v).toBe(9)
    expect(cell('D4')?.v).toBe(120)
    const column = injector.get(TableManager).getTableById('book', tableLayout().tables[0].id)!.getTableColumnByIndex(3)!
    expect((column.getMeta() as Record<string, unknown>).calculatedColumnFormula).toBe('=[@Units]*[@Price]')
    await injector.get(ICommandService).executeCommand('univer.command.undo')
    await tick(20)
    await settle()
    expect(tableLayout().tables[0].columns[1]).toBe('Qty')
    expect(cell('A7')?.f).toBe('=SUM(Orders[Qty])')
  })

  it('fills rows added to the table', async () => {
    await type('D2', '=[@Qty]*[@Price]')
    await tick(20)
    await type('B5', 5)
    await type('C5', 50)
    const tableId = tableLayout().tables[0].id
    await injector.get(ICommandService).executeCommand('sheet.command.set-table-config', { unitId: 'book', tableId, updateRange: { newRange: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 3 } } })
    await tick(30)
    await settle()
    expect(cell('D5')?.f).toBe('=[@Qty]*[@Price]')
    expect(cell('D5')?.v).toBe(250)
    expect(cell('A7')?.v).toBe(14)
  })

  it('turns references into cells when the table is deleted', async () => {
    const tableId = tableLayout().tables[0].id
    await injector.get(ICommandService).executeCommand('sheet.command.delete-table', { unitId: 'book', subUnitId: 's1', tableId })
    await settle()
    expect(cell('A7')?.f).toBe('=SUM($B$2:$B$4)')
  })
})
