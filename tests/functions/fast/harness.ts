import type { ICellData, IWorkbookData } from '@univerjs/presets'
import { ArrayValueObject } from '@univerjs/engine-formula'
import { readSpills } from '../../../src/functions/spills'
import { createHeadlessEngine, type HeadlessEngine } from '../../parity/engine'
import { type Cells, put, seeded, workbookOf } from '../../perf/workbooks'

/**
 * Shared pieces of the fast-lookup tests: random workbooks full of awkward values, and a
 * cell-by-cell comparison of an engine with the fast functions against a stock one.
 */

export type Rnd = () => number

/** Raw cells that exercise criteria and lookups: numbers, numbers as text, mixed-case text, wildcards, blanks, logicals, errors, dates. */
export function awkwardCell(rnd: Rnd): ICellData | undefined {
  const pick = <T>(list: T[]) => list[Math.floor(rnd() * list.length)]
  switch (Math.floor(rnd() * 12)) {
    case 0:
    case 1:
      return { v: pick([0, 1, 2, 3, 5, 5, 7, 10, -1, -2.5, 0.5, 1.25, 100, 1e6]) }
    case 2:
      return { v: pick(['5', ' 5', '5.0', '1e1', '-1', '0', '007', '50%', '1/2/2020', '3']), t: 1 }
    case 3:
    case 4:
      return { v: pick(['north', 'North', 'NORTH', 'south', 'South', 'east', 'b', 'B', 'abc', 'abd', 'Straße', 'STRASSE']), t: 1 }
    case 5:
      return { v: pick(['a*b', 'a?c', '*', '~', 'a~*b', 'n?rth', 'x*', ' north', 'north ', 'TRUE', 'true']), t: 1 }
    case 6:
      return undefined
    case 7:
      return pick([{ v: '', t: 1 }, undefined])
    case 8:
      return { v: pick([1, 0]), t: 3 }
    case 9:
      return { v: pick(['#N/A', '#DIV/0!', '#VALUE!', '#REF!']) }
    case 10:
      return { v: pick([43831, 43832, 43831.5, 45000]), s: 'date' }
    default:
      return { v: Math.round(rnd() * 20) }
  }
}

/** Criteria as typed in a formula (already quoted where needed). */
export const CRITERIA = [
  '5', '"5"', '">5"', '"<=3"', '"<>5"', '"<>"', '"="', '""', '"north"', '"NORTH"', '"No*"', '"?orth"', '"~*"', '"a~*b"',
  '"a*"', '">=b"', '"<c"', 'TRUE', 'FALSE', '"TRUE"', '"#N/A"', '"<>north"', '"=5"', '0', '"0"', '">=1/1/2020"', '"1/2/2020"',
  '1.25', '"1.25"', '-1', '"<0"', '">-2"', '"*"', '"?"', '"strasse"', '"<>*"', '"=north"', '">"', '"<"', '"0.5"', '"50%"',
]

export const STYLES = { date: { n: { pattern: 'yyyy-mm-dd' } } }

/** A one-sheet workbook: `rows` rows of awkward values in A:E, extra criteria/lookup cells in G1:G40, a horizontal block in A301:AX304. */
export function awkwardWorkbook(seed: number, rows: number): { workbook: Partial<IWorkbookData>; cells: Cells } {
  const rnd = seeded(seed)
  const cells: Cells = {}
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < 5; c++) {
      const cell = awkwardCell(rnd)
      if (cell) put(cells, r, c, cell)
    }
  }
  for (let r = 0; r < 40; r++) {
    const cell = awkwardCell(rnd)
    if (cell) put(cells, r, 6, cell)
  }
  // A horizontal block for HLOOKUP: rows 301-304, columns A:AX.
  for (let r = 300; r < 304; r++) {
    for (let c = 0; c < 50; c++) {
      const cell = awkwardCell(rnd)
      if (cell) put(cells, r, c, cell)
    }
  }
  const workbook = workbookOf([{ id: 's1', name: 'Sheet1', rows: Math.max(rows + 400, 2200), columns: 60, cells }])
  workbook.styles = STYLES as never
  return { workbook, cells }
}

export type Dump = Map<string, unknown>

function cellValue(cell: ICellData | null | undefined | void): unknown {
  const v = cell?.v
  if (v === undefined || v === null || v === '') return null
  return v
}

/** Every stored and spilled value, keyed by `sheet!row,column`. */
export function dump(engine: HeadlessEngine): Dump {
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

/** Differing cells, labelled with the formula of the cell where one is known. */
export function differences(a: Dump, b: Dump, formulaAt: (key: string) => string | undefined = () => undefined, limit = 12): string[] {
  const out: string[] = []
  for (const key of new Set([...a.keys(), ...b.keys()])) {
    const x = a.get(key)
    const y = b.get(key)
    if (x === y) continue
    out.push(`${key} ${formulaAt(key) ?? ''}: fast ${String(x)} vs stock ${String(y)}`)
    if (out.length >= limit) break
  }
  return out
}

/** A fast and a stock engine on the same workbook. */
export async function enginePair(workbook: Partial<IWorkbookData>): Promise<[HeadlessEngine, HeadlessEngine]> {
  const fast = createHeadlessEngine({ workbook: structuredClone(workbook), perf: true, fast: true })
  const stock = createHeadlessEngine({ workbook: structuredClone(workbook), perf: true, fast: false })
  await fast.univerAPI.getFormula().onCalculationResultApplied(60_000)
  await stock.univerAPI.getFormula().onCalculationResultApplied(60_000)
  return [fast, stock]
}

/**
 * Makes stock comparisons run cell by cell, never through the engine's inverted index.
 *
 * Univer 1.6.3 answers `range = value` from a per-calculation inverted index once some earlier
 * formula in the same calculation has scanned that column, and cell by cell before that. The
 * two disagree in corners (a blank criterion against cells holding "", numbers equal only after
 * Univer's rounding, numbers stored as text in XMATCH), so stock results there depend on the
 * order formulas happen to run in. The fast functions always use the cell-by-cell rules. To
 * compare them with stock deterministically, the random tests turn the shortcut off in both
 * engines. Returns the undo.
 */
export function cellByCellComparisons(): () => void {
  const proto = ArrayValueObject.prototype as unknown as { usesInvertedIndexCache: () => boolean }
  const original = proto.usesInvertedIndexCache
  proto.usesInvertedIndexCache = () => false
  return () => {
    proto.usesInvertedIndexCache = original
  }
}
