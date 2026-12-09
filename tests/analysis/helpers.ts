import type { Injector } from '@univerjs/presets'
import { IUniverInstanceService } from '@univerjs/presets'
import { SolverService } from '../../src/analysis/solver/service'
import { SolverStore } from '../../src/analysis/store'
import { ToolPakService } from '../../src/analysis/toolpak/service'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import type { CellValue } from '../../src/whatif/refs'

export interface AnalysisRig {
  engine: HeadlessEngine
  injector: Injector
  store: SolverStore
  solver: SolverService
  toolpak: ToolPakService
  set(cells: Record<string, CellValue>): Promise<void>
  get(address: string, sheetName?: string): CellValue
  /** All values of a sheet, by name, as rows. */
  sheetValues(name: string): CellValue[][]
  dispose(): void
}

/** The real formula engine, headless, with the Solver store and services attached as the app attaches them. */
export function createAnalysisRig(): AnalysisRig {
  const engine = createHeadlessEngine({
    workbook: { id: 'book', name: 'Book1', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Model', rowCount: 300, columnCount: 40 } } },
  })
  const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
  injector.get(IUniverInstanceService).focusUnit(engine.univerAPI.getActiveWorkbook()!.getId())
  const store = new SolverStore(injector)
  const solver = new SolverService(engine.univerAPI, store)
  const toolpak = new ToolPakService(engine.univerAPI)
  const book = () => engine.univerAPI.getActiveWorkbook()!
  const sheetByName = (name: string) => book().getSheets().find((sheet) => sheet.getSheetName() === name)
  return {
    engine,
    injector,
    store,
    solver,
    toolpak,
    async set(cells) {
      for (const [address, value] of Object.entries(cells)) book().getSheetBySheetId('s1')!.getRange(address).setValue(value ?? '')
      await engine.set({})
    },
    get(address, sheetName = 'Model') {
      const sheet = sheetByName(sheetName)
      if (!sheet) throw new Error(`No sheet ${sheetName}`)
      const range = sheet.getRange(address)
      return solver.access.value(book().getId(), { sheetId: sheet.getSheetId(), row: range.getRow(), column: range.getColumn() })
    },
    sheetValues(name) {
      const sheet = sheetByName(name)
      if (!sheet) throw new Error(`No sheet ${name}`)
      const rows: CellValue[][] = []
      const last = sheet.getLastRow()
      const lastColumn = sheet.getLastColumn()
      for (let r = 0; r <= last; r++) {
        const line: CellValue[] = []
        for (let c = 0; c <= lastColumn; c++) line.push(solver.access.value(book().getId(), { sheetId: sheet.getSheetId(), row: r, column: c }))
        rows.push(line)
      }
      return rows
    },
    dispose() {
      store.dispose()
      engine.dispose()
    },
  }
}
