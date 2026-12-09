import type { ICellData, Injector, IWorkbookData } from '@univerjs/presets'
import { AstTreeBuilder } from '@univerjs/engine-formula'
import { afterEach, describe, expect, it } from 'vitest'
import { readSpills } from '../../src/functions/spills'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { type Cells, put, seeded, workbookOf } from './workbooks'

/**
 * The recalculation speed-ups (src/functions/perf) must not change any result.
 *
 * Two engines get the same workbook and the same random sequence of edits: one with
 * the speed-ups, one stock. After every step all cells are compared, spilled cells
 * included; at the end the patched engine is also compared against a forced full
 * recalculation of itself. The workbook covers the features most likely to be hurt
 * by stale caches: dynamic arrays, volatile functions, iterative circular references,
 * LET/LAMBDA (rewritten on the way in), defined names, other sheets, inserted and
 * deleted rows, a formula filled down.
 *
 * What the parse-cache patch changes is that trees stay cached in workbooks with
 * more formulas than stock's 5,000-tree cache. A workbook that big makes the stock
 * engine take seconds per edit here (it re-parses everything, repeatedly for the
 * address functions), so instead the stock engine's cache is shrunk to STOCK_TREES:
 * the stock code, evicting as it does in a big workbook, against the patched engine
 * keeping every tree, as it does in a big workbook.
 */

const FILLER = 300
const STOCK_TREES = 40
/** Cells whose values legitimately differ between two engines (random numbers, the clock). */
const NONDETERMINISTIC = new Set(['s1!0,17', 's1!1,17'])
/**
 * The iterative circular pair converges to within maxChange (0.001) of the fixed point, from
 * wherever the previous calculation left it, in an order that follows the engine's random
 * dependency-tree ids. Two engines (or two runs of one) agree to about that tolerance only.
 */
const ITERATIVE = new Set(['s1!0,18', 's1!1,18'])

function workbook(): Partial<IWorkbookData> {
  const s1: Cells = {}
  const s2: Cells = {}
  const f = (r: number, c: number, text: string) => put(s1, r, c, { f: text })
  for (let r = 0; r < 10; r++) {
    put(s1, r, 0, { v: (r % 9) + 1 })
    f(r, 1, `=A${r + 1}*2`)
  }
  f(0, 2, '=SUM(A1:A10)')
  f(1, 2, '=Inputs!A1*C1')
  f(2, 2, '=C1+Inputs!B2')
  // Dynamic arrays and the spill operator.
  f(0, 12, '=SEQUENCE(A1,2)')
  f(0, 14, '=SUM(M1#)')
  f(0, 15, '=SORT(A1:A10)')
  f(0, 16, '=FILTER(A1:A10,A1:A10>5,"none")')
  f(1, 14, '=ROWS(P1#)+COUNT(Q1#)')
  // LET and LAMBDA, including the forms rewrite.ts reduces.
  f(0, 6, '=LET(x,A1*3,y,A2,x+y)')
  f(1, 6, '=LAMBDA(a,b,a*b)(A3,A4)')
  f(2, 6, '=LET(sq,LAMBDA(v,v*v),sq(A5)+sq(A6))')
  f(3, 6, '=SUM(MAP(A1:A3,LAMBDA(v,v+1)))')
  // Volatile and address functions.
  f(0, 17, '=RAND()')
  f(1, 17, '=NOW()')
  f(2, 17, '=OFFSET(A1,MOD(A2,5),0)')
  f(3, 17, '=INDIRECT("A"&(MOD(A3,9)+1))')
  f(4, 17, '=INDIRECT("Inputs!A1")*2')
  f(5, 17, '=INDEX(B1:B10,MOD(A4,10)+1)')
  // An iterative circular pair (converges).
  f(0, 18, '=(S2+A1)/2')
  f(1, 18, '=S1/2+1')
  // A chain through the rows that get inserted and deleted.
  f(0, 19, '=A1')
  for (let r = 1; r < 30; r++) f(r, 19, `=T${r}+${r % 3}`)
  // Defined names (created after load, see below).
  f(4, 2, '=TaxRate*C1')
  f(5, 2, '=SUM(InputBlock)')
  // Filler: distinct formulas, then one formula filled down, both reaching back to the top.
  for (let i = 0; i < FILLER; i++) {
    const r = 100 + i
    const n = r + 1
    put(s1, r, 7, { v: i % 17 })
    put(s1, r, 8, { v: i % 5 })
    put(s1, r, 9, { v: 1 })
    f(r, 10, `=H${n}*2+SUM(I${n}:J${n})`)
    put(s1, r, 11, i === 0 ? { f: '=K101+$A$1', si: 'fill' } : { si: 'fill' })
  }
  f(30, 2, `=SUM(K101:K${100 + FILLER})+SUM(L101:L${100 + FILLER})`)
  put(s2, 0, 0, { v: 3 })
  put(s2, 0, 1, { v: 0.2 })
  put(s2, 1, 1, { v: 7 })
  const data = workbookOf([
    { id: 's1', name: 'Sheet1', rows: 100 + FILLER + 20, columns: 24, cells: s1 },
    { id: 's2', name: 'Inputs', rows: 50, columns: 6, cells: s2 },
  ])
  data.calculationSettings = { iterativeCalculation: true, maxIterations: 100, maxChange: 0.001 } as never
  return data
}

type Dump = Map<string, unknown>

function cellValue(cell: ICellData | null | undefined | void): unknown {
  const v = cell?.v
  if (v === undefined || v === null || v === '') return null
  return typeof v === 'number' ? Number(v.toPrecision(12)) : v
}

/** Every stored value and every spilled value, keyed by `sheet!row,column`. */
function dump(engine: HeadlessEngine): Dump {
  const out: Dump = new Map()
  const wb = engine.univerAPI.getActiveWorkbook()!
  const spills = readSpills(engine.univerAPI, wb.getId())
  for (const sheet of wb.getSheets()) {
    const id = sheet.getSheetId()
    sheet.getSheet().getCellMatrix().forValue((r, c, cell) => {
      const v = cellValue(cell)
      if (v !== null) out.set(`${id}!${r},${c}`, v)
    })
    for (const [r, row] of Object.entries(spills[id]?.cells ?? {})) {
      for (const [c, cell] of Object.entries(row)) {
        const v = cellValue(cell)
        if (v !== null && !out.has(`${id}!${r},${c}`)) out.set(`${id}!${r},${c}`, v)
      }
    }
  }
  return out
}

function differences(a: Dump, b: Dump, skip = NONDETERMINISTIC): string[] {
  const out: string[] = []
  for (const key of new Set([...a.keys(), ...b.keys()])) {
    if (skip.has(key)) continue
    const x = a.get(key)
    const y = b.get(key)
    if (ITERATIVE.has(key) && typeof x === 'number' && typeof y === 'number' && Math.abs(x - y) < 0.01) continue
    if (x !== y) out.push(`${key}: ${String(a.get(key))} vs ${String(b.get(key))}`)
    if (out.length > 10) break
  }
  return out
}

type Op = (engine: HeadlessEngine) => void

function randomOps(count: number, seed: number): Array<[string, Op]> {
  const rnd = seeded(seed)
  const int = (n: number) => Math.floor(rnd() * n)
  const ops: Array<[string, Op]> = []
  for (let i = 0; i < count; i++) {
    const kind = int(10)
    const sheet = (e: HeadlessEngine, id = 's1') => e.univerAPI.getActiveWorkbook()!.getSheetBySheetId(id)!
    if (kind <= 3) {
      const row = int(10) + 1
      const value = int(9) + 1
      ops.push([`A${row}=${value}`, (e) => void sheet(e).getRange(`A${row}`).setValue(value)])
    } else if (kind === 4) {
      const value = int(20)
      ops.push([`Inputs!A1=${value}`, (e) => void sheet(e, 's2').getRange('A1').setValue(value)])
    } else if (kind === 5) {
      const row = 101 + int(FILLER)
      const value = int(50)
      ops.push([`H${row}=${value}`, (e) => void sheet(e).getRange(`H${row}`).setValue(value)])
    } else if (kind === 6) {
      const row = int(10) + 1
      const factor = int(4) + 2
      ops.push([`B${row}==A${row}*${factor}`, (e) => void sheet(e).getRange(`B${row}`).setValue(`=A${row}*${factor}`)])
    } else if (kind === 7) {
      const row = 12 + int(15)
      ops.push([`insert row ${row}`, (e) => void sheet(e).insertRowBefore(row)])
    } else if (kind === 8) {
      const row = 12 + int(15)
      ops.push([`delete row ${row}`, (e) => void sheet(e).deleteRow(row)])
    } else {
      const value = (int(9) + 1) / 10
      ops.push([`Inputs!B1=${value}`, (e) => void sheet(e, 's2').getRange('B1').setValue(value)])
    }
  }
  return ops
}

let engines: HeadlessEngine[] = []
afterEach(() => {
  for (const e of engines) e.dispose()
  engines = []
})

async function start(perf: boolean): Promise<HeadlessEngine> {
  const engine = createHeadlessEngine({ workbook: workbook(), perf })
  engines.push(engine)
  if (!perf) {
    const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
    ;(injector.get(AstTreeBuilder) as unknown as { cacheService: { _asts: { limit: number } } }).cacheService._asts.limit = STOCK_TREES
  }
  await engine.univerAPI.getFormula().onCalculationResultApplied(60_000)
  const wb = engine.univerAPI.getActiveWorkbook()!
  wb.insertDefinedName('TaxRate', 'Inputs!$B$1')
  wb.insertDefinedName('InputBlock', 'Sheet1!$A$1:$B$3')
  await engine.set({})
  return engine
}

describe('recalculation speed-ups give the stock results', () => {
  it.each([1, 2, 3])('random edit sequence %i: same values as the stock engine, and as a full recalculation', async (seed) => {
    const patched = await start(true)
    const stock = await start(false)
    expect(differences(dump(patched), dump(stock))).toEqual([])
    const rand = () => patched.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s1')!.getRange('R1').getValue()
    for (const [label, op] of randomOps(16, seed)) {
      const before = rand()
      const t0 = performance.now(); op(patched)
      await patched.set({}); const t1 = performance.now(); op(stock)
      
      await stock.set({}); console.info(`[eq] ${label}: patched ${(t1 - t0).toFixed(0)} ms, stock ${(performance.now() - t1).toFixed(0)} ms`)
      expect(differences(dump(patched), dump(stock)), `after ${label}`).toEqual([])
      // RAND() is volatile: every recalculation gives it a new value.
      expect(rand(), `RAND() after ${label}`).not.toBe(before)
    }
    const incremental = dump(patched)
    patched.univerAPI.getFormula().executeCalculation()
    await patched.set({})
    expect(differences(incremental, dump(patched))).toEqual([])
    // Spot checks that the interesting cells hold what they should, not just the same thing twice.
    expect(patched.get('O1')).toBe(((patched.get('A1') as number) * ((patched.get('A1') as number) * 2 + 1)))
    expect(patched.get('S2')).toBeCloseTo((patched.get('S1') as number) / 2 + 1, 2)
    expect(patched.get('C5')).toBeCloseTo((stock.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s2')!.getRange('B1').getValue() as number) * (patched.get('C1') as number), 10)
  }, 120_000)

  // Stock Univer kept the #NAME? parsed before a name existed (hidden in big workbooks by the overflowing cache).
  it('picks up a name defined after the formula, and a name pointed elsewhere', async () => {
    const patched = await start(true)
    // start() defined both names after the formulas were first calculated.
    expect(patched.get('C5')).toBeCloseTo(0.2 * (patched.get('C1') as number), 10)
    const a = (address: string) => patched.get(address) as number
    expect(patched.get('C6')).toBe(a('A1') + a('A2') + a('A3') + a('B1') + a('B2') + a('B3'))
    patched.univerAPI.getActiveWorkbook()!.getDefinedName('InputBlock')!.setRef('Sheet1!$A$1:$A$2')
    await patched.set({})
    expect(patched.get('C6')).toBe(a('A1') + a('A2'))
  }, 60_000)
})
