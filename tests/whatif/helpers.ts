import type { Injector, IWorkbookData } from '@univerjs/presets'
import { IUniverInstanceService } from '@univerjs/presets'
import { parseCell } from '../../src/io/a1'
import type { CellRef, CellValue } from '../../src/whatif/refs'
import { WhatIfService, type WhatIfHooks } from '../../src/whatif/service'
import { WhatIfStore } from '../../src/whatif/store'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

export const UNIT = 'parity'

export interface Rig {
  engine: HeadlessEngine
  injector: Injector
  store: WhatIfStore
  service: WhatIfService
  /** Writes cells on any sheet (default the first) and waits for the recalculation. */
  set(cells: Record<string, CellValue>, sheetId?: string): Promise<void>
  /** Stored value at full precision. */
  get(address: string, sheetId?: string): CellValue
  dispose(): void
}

/** `B3` -> a cell reference on `sheetId`. */
export function at(address: string, sheetId = 's1'): CellRef {
  const cell = parseCell(address)
  if (!cell) throw new Error(`Not a cell: ${address}`)
  return { sheetId, ...cell }
}

export function twoSheets(): Partial<IWorkbookData> {
  return {
    id: UNIT,
    sheetOrder: ['s1', 's2'],
    sheets: {
      s1: { id: 's1', name: 'Sheet1', rowCount: 400, columnCount: 60 },
      s2: { id: 's2', name: 'Inputs', rowCount: 200, columnCount: 30 },
    },
  }
}

/** The real engine, headless, with the what-if store and service attached as the app attaches them. */
export function createRig(workbook: Partial<IWorkbookData> = twoSheets(), hooks?: WhatIfHooks): Rig {
  const engine = createHeadlessEngine({ workbook })
  const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
  // Undo and redo act on the focused workbook; nothing focuses one without a UI.
  injector.get(IUniverInstanceService).focusUnit(engine.univerAPI.getActiveWorkbook()!.getId())
  const store = new WhatIfStore(injector)
  const service = new WhatIfService(engine.univerAPI, store, hooks)
  const sheetOf = (sheetId: string) => engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(sheetId)!
  return {
    engine,
    injector,
    store,
    service,
    async set(cells, sheetId = 's1') {
      for (const [address, value] of Object.entries(cells)) sheetOf(sheetId).getRange(address).setValue(value ?? '')
      await engine.set({})
    },
    get(address, sheetId = 's1') {
      return service.valueOf(engine.univerAPI.getActiveWorkbook()!.getId(), at(address, sheetId))
    },
    dispose() {
      service.dispose()
      store.dispose()
      engine.dispose()
    },
  }
}
