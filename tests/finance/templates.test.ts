import type { Injector, IWorkbookData } from '@univerjs/presets'
import { IUniverInstanceService } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { createAuditEngine } from '../../src/audit/engine'
import { readSpills } from '../../src/functions/spills'
import { DEFAULT_ALLOW_LIST } from '../../src/finance/store'
import { FINANCE_TEMPLATES } from '../../src/finance/templates'
import { decodeFile, encodeFile } from '../../src/io'
import { parseCell } from '../../src/io/a1'
import { WhatIfService } from '../../src/whatif/service'
import { WhatIfStore } from '../../src/whatif/store'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

let engine: HeadlessEngine | null = null
let cleanup: Array<() => void> = []
afterEach(() => {
  cleanup.forEach((fn) => fn())
  cleanup = []
  engine?.dispose()
  engine = null
})

/** Opens a template the way the app does (a .sheet round trip, stores in place first), calculated, data tables filled. */
async function open(data: Partial<IWorkbookData>) {
  engine = createHeadlessEngine()
  const api = engine.univerAPI
  const injector = (api as unknown as { _injector: Injector })._injector
  const store = new WhatIfStore(injector)
  const service = new WhatIfService(api, store)
  cleanup.push(() => service.dispose(), () => store.dispose())
  // Through the native file format, as Save and Open would.
  const bytes = await encodeFile('sheet', data as IWorkbookData)
  const decoded = await decodeFile('template.sheet', bytes)
  const unitId = 'template'
  const workbook = api.createWorkbook({ ...decoded, id: unitId })
  injector.get(IUniverInstanceService).focusUnit(unitId)
  api.setCurrent?.(unitId)
  await api.getFormula().onCalculationResultApplied()
  await service.tablesSettled(unitId)
  await new Promise((r) => setTimeout(r, 50))
  const spills = readSpills(api, unitId)
  const value = (sheetName: string, address: string) => {
    const sheet = workbook.getSheetByName(sheetName)!
    const { row, column } = parseCell(address)!
    const raw = sheet.getSheet().getCellRaw(row, column)
    const v = raw?.v ?? spills[sheet.getSheetId()]?.cells[row]?.[column]?.v ?? null
    return raw?.t === 3 ? v === 1 || v === true : v
  }
  return { api, injector, workbook, unitId, value, service }
}

describe('finance templates', () => {
  for (const template of FINANCE_TEMPLATES) {
    it(`${template.title}: calculates with no errors and every check is TRUE`, async () => {
      const { workbook, value, injector, unitId } = await open(template.build())
      const errors: string[] = []
      let formulas = 0
      for (const sheet of workbook.getSheets()) {
        sheet.getSheet().getCellMatrix().forValue((row, column, cell) => {
          if (cell?.f || cell?.si) formulas++
          if (typeof cell?.v === 'string' && /^#[A-Z/0!?_]+/.test(cell.v)) errors.push(`${sheet.getSheetName()}!${row},${column}: ${cell.v} ${cell.f ?? ''}`)
          if ((cell?.f || cell?.si) && (cell.v === undefined || cell.v === null)) errors.push(`${sheet.getSheetName()}!${row},${column}: not calculated ${cell.f ?? ''}`)
        })
      }
      expect(errors).toEqual([])
      expect(formulas).toBeGreaterThan(20)
      for (const check of template.checks) {
        const [sheetName, address] = check.split('!')
        expect(value(sheetName, address), check).toBe(true)
      }
      // A model built by the book passes its own model check: no hard-coded numbers, no inconsistent formulas, no loops.
      const result = await createAuditEngine(injector).modelCheck({ unitId, allow: DEFAULT_ALLOW_LIST })
      expect(result.findings.filter((f) => f.severity !== 'low').map((f) => `${f.rule} ${f.sheetId}!${f.row},${f.column} ${f.formula}`)).toEqual([])
    })
  }

  it('DCF: the sensitivity table is calculated by the data table and agrees with the model', async () => {
    const { value } = await open(FINANCE_TEMPLATES.find((t) => t.id === 'dcf')!.build())
    const price = value('DCF', 'C56') as number
    expect(price).toBeGreaterThan(0)
    // Middle of the table: zero WACC adjustment, 2.5% growth (the inputs as they stand).
    expect(value('DCF', 'F65')).toBeCloseTo(price, 9)
    // Higher WACC, lower value; higher growth, higher value.
    expect(value('DCF', 'F67') as number).toBeLessThan(price)
    expect(value('DCF', 'H65') as number).toBeGreaterThan(price)
    expect(value('DCF', 'C45')).toBeGreaterThan(0)
  })

  it('LBO: returns are positive and debt is swept', async () => {
    const { value } = await open(FINANCE_TEMPLATES.find((t) => t.id === 'lbo')!.build())
    expect(value('LBO', 'C61') as number).toBeGreaterThan(1)
    expect(value('LBO', 'E61') as number).toBeGreaterThan(0)
    expect(value('LBO', 'D50') as number).toBeGreaterThan(0)
  })

  it('loan: payment matches the PMT formula', async () => {
    const { value } = await open(FINANCE_TEMPLATES.find((t) => t.id === 'loan')!.build())
    const r = 0.065 / 12
    const n = 120
    expect(value('Loan', 'G7')).toBeCloseTo((250_000 * r) / (1 - (1 + r) ** -n), 6)
    expect(value('Loan', 'F134')).toBeCloseTo(0, 6)
    expect(value('Loan', 'D200')).toBe(0)
  })
})

describe('dated cash flows template', () => {
  it('calculates XIRR, XNPV, MOIC and the payback date to known values', async () => {
    const { value } = await open(FINANCE_TEMPLATES.find((t) => t.id === 'dated-cash-flows')!.build())
    const flows: Array<[number, number]> = [
      [45306, -1_000_000], [45382, -250_000], [45565, 50_000], [45747, 120_000], [45930, 150_000],
      [46112, 200_000], [46295, 250_000], [46477, 300_000], [46660, 350_000], [46934, 600_000],
    ]
    // Excel's definitions, computed independently: XNPV discounts by (d - d0) / 365 days.
    const xnpv = (rate: number) => flows.reduce((sum, [d, v]) => sum + v / (1 + rate) ** ((d - flows[0][0]) / 365), 0)
    let lo = -0.5
    let hi = 1
    for (let i = 0; i < 200; i++) {
      const mid = (lo + hi) / 2
      if (xnpv(mid) > 0) lo = mid
      else hi = mid
    }
    expect(value('Cash flows', 'G5') as number).toBeCloseTo(lo, 7)
    expect(value('Cash flows', 'G6') as number).toBeCloseTo(xnpv(0.1), 4)
    expect(value('Cash flows', 'G7') as number).toBeCloseTo(2_020_000 / 1_250_000, 12)
    // Cumulative cash first reaches zero or more on 2027-09-30 (−1,250,000 + 1,420,000).
    expect(value('Cash flows', 'G8')).toBe(46660)
    expect(value('Cash flows', 'G11')).toBe(770_000)
  })
})
