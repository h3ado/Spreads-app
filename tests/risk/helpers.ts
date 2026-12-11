import type { IWorkbookData } from '@univerjs/presets'
import { RiskService } from '../../src/risk/service'
import { RiskStore } from '../../src/risk/store'
import { createRig as createWhatIfRig, type Rig as WhatIfRig } from '../whatif/helpers'

export { at, twoSheets, UNIT } from '../whatif/helpers'

export interface Rig extends WhatIfRig {
  riskStore: RiskStore
  risk: RiskService
  unitId: string
  /** Sets a cell (text starting with = is a formula) and waits for the recalculation. */
  formula(cells: Record<string, string | number>, sheetId?: string): Promise<void>
}

/** The headless engine with the what-if and risk services attached as the app attaches them. */
export function createRig(workbook?: Partial<IWorkbookData>): Rig {
  const base = createWhatIfRig(workbook)
  const riskStore = new RiskStore(base.injector)
  const risk = new RiskService(base.engine.univerAPI, riskStore, base.service)
  const unitId = base.engine.univerAPI.getActiveWorkbook()!.getId()
  return {
    ...base,
    riskStore,
    risk,
    unitId,
    async formula(cells, sheetId) {
      const id = sheetId ?? base.engine.univerAPI.getActiveWorkbook()!.getSheets()[0].getSheetId()
      const sheet = base.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(id)!
      for (const [address, value] of Object.entries(cells)) sheet.getRange(address).setValue(value)
      await base.engine.set({})
    },
    dispose() {
      riskStore.dispose()
      base.dispose()
    },
  }
}
