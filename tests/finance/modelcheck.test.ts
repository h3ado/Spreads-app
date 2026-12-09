import { afterEach, describe, expect, it } from 'vitest'
import type { CellInfo, RuleSheet } from '../../src/audit/errors/rules'
import { type ModelFinding, runModelCheck } from '../../src/audit/model-check'
import { DEFAULT_ALLOW_LIST } from '../../src/finance/store'
import { columnName, parseCell } from '../../src/io/a1'
import { createRig, type Rig, UNIT } from '../audit/helpers'

let rig: Rig
afterEach(() => rig?.dispose())

const label = (finding: ModelFinding) => `${finding.rule}:${columnName(finding.column)}${finding.row + 1}`

/** A plain sheet from `{ A1: value or '=formula' }`; text values written with a leading ' are stored as text. */
function plainSheet(cells: Record<string, string | number>): { sheet: RuleSheet; formulas: Array<[number, number]>; texts: Array<[number, number]> } {
  const map = new Map<string, CellInfo>()
  const formulas: Array<[number, number]> = []
  const texts: Array<[number, number]> = []
  for (const [address, raw] of Object.entries(cells)) {
    const { row, column } = parseCell(address)!
    if (typeof raw === 'string' && raw.startsWith('=')) {
      map.set(`${row},${column}`, { value: 0, formula: raw, text: false })
      formulas.push([row, column])
    } else if (typeof raw === 'string') {
      map.set(`${row},${column}`, { value: raw.replace(/^'/, ''), formula: null, text: true })
      texts.push([row, column])
    } else map.set(`${row},${column}`, { value: raw, formula: null, text: false })
  }
  return {
    formulas: formulas.sort((a, b) => a[0] - b[0] || a[1] - b[1]),
    texts,
    sheet: { rowCount: 100, columnCount: 30, cell: (r, c) => map.get(`${r},${c}`) ?? null, protection: null, tables: [] },
  }
}

describe('model check rules', () => {
  it('finds hard-coded numbers, honouring the allow-list', () => {
    const { sheet, formulas, texts } = plainSheet({ A1: 5, B1: '=A1*1.2', B2: '=A1*12', B3: '=A1/1000', B4: '=ROUND(A1*0.07,2)' })
    const run = (allow: readonly number[]) => runModelCheck([{ sheetId: 's1', sheet, formulas, texts }], [], { allow, rules: { hardCoded: true, emptyReference: false } })
    expect(run(DEFAULT_ALLOW_LIST).findings.filter((f) => f.rule === 'hardCoded').map(label)).toEqual(['hardCoded:B1', 'hardCoded:B4'])
    const strict = run([0, 1]).findings.filter((f) => f.rule === 'hardCoded')
    expect(strict.map(label)).toEqual(['hardCoded:B1', 'hardCoded:B2', 'hardCoded:B3', 'hardCoded:B4'])
    expect(strict[0]).toMatchObject({ severity: 'medium', reason: expect.stringContaining('1.2'), formula: '=A1*1.2' })
  })

  it('finds a formula inconsistent with both neighbours in its row and in its column', () => {
    const { sheet, formulas, texts } = plainSheet({
      A1: 1, B1: 2, C1: 3, D1: 4,
      A2: '=A1*2', B2: '=B1*2', C2: '=C1+5', D2: '=D1*2',
      F1: 1, F2: 2, F3: 3, G1: '=F1+1', G2: '=F2-1', G3: '=F3+1',
    })
    const found = runModelCheck([{ sheetId: 's1', sheet, formulas, texts }], [], { allow: DEFAULT_ALLOW_LIST, rules: { hardCoded: false } }).findings
    expect(found.filter((f) => f.rule === 'inconsistentFormula').map(label)).toEqual(['inconsistentFormula:C2', 'inconsistentFormula:G2'])
    expect(found.find((f) => f.rule === 'inconsistentFormula')!.severity).toBe('high')
  })

  it('finds totals that omit adjacent numbers, numbers stored as text and references to empty cells', () => {
    const { sheet, formulas, texts } = plainSheet({ A1: 10, A2: 20, A3: 30, A4: 40, A5: '=SUM(A1:A3)', C1: "'1,250", C2: "'Revenue", D1: '=Z9*2' })
    const found = runModelCheck([{ sheetId: 's1', sheet, formulas, texts }], [], { allow: DEFAULT_ALLOW_LIST }).findings.map(label)
    expect(found).toContain('omittedCells:A5')
    expect(found).toContain('numberAsText:C1')
    expect(found).not.toContain('numberAsText:C2')
    expect(found).toContain('emptyReference:D1')
  })

  it('lists circular references first, and lets rules be turned off', () => {
    const { sheet, formulas, texts } = plainSheet({ A1: '=B1+1', B1: '=A1+1' })
    const circular = [{ sheetId: 's1', row: 0, column: 0 }, { sheetId: 's1', row: 0, column: 1 }]
    const all = runModelCheck([{ sheetId: 's1', sheet, formulas, texts }], circular, { allow: DEFAULT_ALLOW_LIST }).findings
    expect(all.slice(0, 2).map(label)).toEqual(['circular:A1', 'circular:B1'])
    expect(all[0].severity).toBe('high')
    expect(runModelCheck([{ sheetId: 's1', sheet, formulas, texts }], circular, { allow: [], rules: { circular: false } }).findings.some((f) => f.rule === 'circular')).toBe(false)
  })
})

describe('model check in the audit engine', () => {
  it('checks every formula of every sheet, with the engine\'s circular references', async () => {
    rig = createRig()
    await rig.set({ A1: 100, A2: 200, A3: 300, A4: '=SUM(A1:A2)', B1: '=A1*1.07', B2: '=A2*1.07', B3: '=A3+1', B4: '=A4*1.07', C1: '=C2+1', C2: '=C1+1' })
    await rig.set({ B1: '=Sheet1!A2*1.5' }, 's2')
    // A number typed after an apostrophe: stored as text.
    rig.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s2')!.getRange('A1').setValue({ v: '42', t: 1 })
    const result = await rig.audit.modelCheck({ unitId: UNIT, allow: DEFAULT_ALLOW_LIST })
    const found = result.findings.map((f) => `${f.sheetId}!${label(f)}`)
    expect(found).toEqual(expect.arrayContaining([
      's1!circular:C1', 's1!circular:C2', 's1!omittedCells:A4', 's1!hardCoded:B1', 's1!inconsistentFormula:B3', 's2!numberAsText:A1', 's2!hardCoded:B1',
    ]))
    expect(result.formulas).toBe(8)
    // One sheet only.
    const one = await rig.audit.modelCheck({ unitId: UNIT, allow: DEFAULT_ALLOW_LIST, sheetIds: ['s2'] })
    expect(one.findings.every((f) => f.sheetId === 's2')).toBe(true)
  })
})

// Opt-in (FINANCE_BENCH=1): 50,000 formulas take ~25 s to enter into the headless engine.
describe.runIf(process.env.FINANCE_BENCH)('model check speed', () => {
  it('checks 50,000 formulas in under 2 seconds', async () => {
    rig = createRig({ id: UNIT, sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 10_010, columnCount: 12 } } })
    const rows = 10_000
    const values: unknown[][] = []
    for (let r = 1; r <= rows; r++) {
      const above = r === 1 ? '0' : `E${r - 1}`
      // A planted hard-coded number every 1,000 rows, and an inconsistent formula in row 5,000.
      const d = r % 1000 === 0 ? `=C${r}*1.07` : `=C${r}*$J$1`
      values.push([r, r * 2, r === 5000 ? `=A${r}-B${r}` : `=A${r}+B${r}`, d, `=D${r}+${above}`, `=SUM(A${r}:E${r})`, `=IF(F${r}>100,C${r},D${r})`])
    }
    const sheet = rig.engine.univerAPI.getActiveWorkbook()!.getActiveSheet()
    sheet.getRange('J1').setValue(1.5)
    sheet.getRange(0, 0, rows, 7).setValues(values as never)
    await rig.engine.set({})
    let started = performance.now()
    await rig.audit.stats({ unitId: UNIT })
    const graphMs = performance.now() - started
    started = performance.now()
    const result = await rig.audit.modelCheck({ unitId: UNIT, allow: DEFAULT_ALLOW_LIST })
    const checkMs = performance.now() - started
    console.log(`[finance bench] graph ${graphMs.toFixed(0)} ms, model check ${checkMs.toFixed(0)} ms (in-engine ${result.ms.toFixed(0)} ms), ${result.formulas} formulas, ${result.findings.length} findings`)
    expect(result.formulas).toBe(50_000)
    expect(result.findings.filter((f) => f.rule === 'hardCoded')).toHaveLength(10)
    expect(result.findings.some((f) => f.rule === 'inconsistentFormula' && f.row === 4999 && f.column === 2)).toBe(true)
    expect(checkMs).toBeLessThan(2000)
  }, 120_000)
})
