import { describe, expect, it } from 'vitest'
import { matchSequences, pairGaps } from '../../src/workbook/align'
import { diffWorkbooks, type Snapshot, type SnapshotCell } from '../../src/workbook/diff'
import { relativeFormula } from '../../src/workbook/relative'

/** A one-sheet snapshot from rows of plain values; strings starting with "=" are formulas. */
function sheetOf(rows: Array<Array<string | number | null>>, name = 'Data', id = 's1', styles?: Snapshot['styles']): Snapshot {
  const cellData: Record<number, Record<number, SnapshotCell>> = {}
  rows.forEach((row, r) => row.forEach((value, c) => {
    if (value === null) return
    ;(cellData[r] ??= {})[c] = typeof value === 'string' && value.startsWith('=') ? { f: value, v: 0 } : { v: value }
  }))
  return { sheetOrder: [id], sheets: { [id]: { id, name, cellData } }, styles }
}

const table = (n: number, columns = 4) => Array.from({ length: n }, (_, r) => Array.from({ length: columns }, (_, c) => `r${r}c${c}`) as Array<string | number | null>)

describe('sequence alignment', () => {
  it('matches the longest common subsequence', () => {
    expect(matchSequences([1, 2, 3, 4], [1, 9, 2, 3, 4])).toEqual([[0, 0], [1, 2], [2, 3], [3, 4]])
    expect(matchSequences([1, 2, 3], [3, 2, 1]).length).toBe(1)
  })

  it('pairs leftovers between matches as changed, the rest as inserted or deleted', () => {
    const result = pairGaps(4, 5, [[0, 0], [3, 4]])
    expect(result.pairs).toEqual([[0, 0], [1, 1], [2, 2], [3, 4]])
    expect(result.inserted).toEqual([3])
    expect(result.deleted).toEqual([])
  })

  it('makes formulas relative to their cell', () => {
    expect(relativeFormula('=A5*2', 4, 1)).toBe(relativeFormula('=A6*2', 5, 1))
    expect(relativeFormula('=$A$1+"A1"', 0, 0)).toBe('=R1C1+"A1"')
    expect(relativeFormula("='My A1'!B2+LOG10(4)", 1, 1)).toBe("='My A1'!R[0]C[0]+LOG10(4)")
  })
})

describe('aligned workbook compare', () => {
  it('reports one inserted row, not every row below it changed', () => {
    const before = table(50)
    const after = [...before.slice(0, 10), ['new', 'row', 'here', 'x'], ...before.slice(10)]
    const diff = diffWorkbooks(sheetOf(before), sheetOf(after), { align: true })
    const sheet = diff.sheets[0]
    expect(sheet.rows).toEqual({ inserted: [10], deleted: [] })
    expect(sheet.columns).toEqual({ inserted: [], deleted: [] })
    expect(sheet.counts).toEqual({ added: 0, removed: 0, changed: 0 })
    expect(sheet.rowMap![11]).toBe(10)
    // Without alignment, everything from row 11 down differs.
    expect(diffWorkbooks(sheetOf(before), sheetOf(after)).counts.changed).toBeGreaterThan(150)
  })

  it('reports deleted rows and still finds an edit below them', () => {
    const before = table(30)
    const after = [...before.slice(0, 5), ...before.slice(8)].map((row) => [...row])
    after[20][2] = 'edited'
    const sheet = diffWorkbooks(sheetOf(before), sheetOf(after), { align: true }).sheets[0]
    expect(sheet.rows).toEqual({ inserted: [], deleted: [5, 6, 7] })
    expect(sheet.changes).toHaveLength(1)
    expect(sheet.changes[0]).toMatchObject({ address: 'C21', beforeAddress: 'C24', kind: 'changed', valueChanged: true })
  })

  it('reports inserted and deleted columns', () => {
    const before = table(20, 6)
    const after = before.map((row) => [row[0], `ins${row[0]}`, ...row.slice(1, 4), ...row.slice(5)])
    const sheet = diffWorkbooks(sheetOf(before), sheetOf(after), { align: true }).sheets[0]
    expect(sheet.columns).toEqual({ inserted: [1], deleted: [4] })
    expect(sheet.rows).toEqual({ inserted: [], deleted: [] })
    expect(sheet.counts.changed + sheet.counts.added + sheet.counts.removed).toBe(0)
  })

  it('does not report formulas that only moved with an inserted row', () => {
    const before = Array.from({ length: 10 }, (_, r): Array<string | number | null> => [r * 3, `=A${r + 1}*2`])
    const after = [[999, 'note'] as Array<string | number | null>, ...before.map((_, r): Array<string | number | null> => [r * 3, `=A${r + 2}*2`])]
    const sheet = diffWorkbooks(sheetOf(before), sheetOf(after), { align: true }).sheets[0]
    expect(sheet.rows!.inserted).toEqual([0])
    expect(sheet.changes).toEqual([])
  })

  it('tells formula-only changes from value-only changes', () => {
    const before: Snapshot = { sheetOrder: ['s'], sheets: { s: { id: 's', name: 'S', cellData: { 0: { 0: { v: 1 }, 1: { f: '=A1+1', v: 2 }, 2: { f: '=A1*2', v: 2 } } } } } }
    const after: Snapshot = { sheetOrder: ['s'], sheets: { s: { id: 's', name: 'S', cellData: { 0: { 0: { v: 1 }, 1: { f: '=A1*2', v: 2 }, 2: { f: '=A1*2', v: 3 } } } } } }
    const changes = diffWorkbooks(before, after, { align: true }).sheets[0].changes
    expect(changes.map((c) => [c.address, c.formulaChanged, c.valueChanged])).toEqual([['B1', true, false], ['C1', false, true]])
  })

  it('compares number formats, fonts, fills, borders and alignment', () => {
    const styles = { bold: { bl: 1 }, money: { n: { pattern: '$#,##0.00' } }, plain: {} }
    const before: Snapshot = { sheetOrder: ['s'], styles, sheets: { s: { id: 's', name: 'S', cellData: { 0: { 0: { v: 1, s: 'plain' }, 1: { v: 2, s: 'money' }, 2: { v: 3 } } } } } }
    const after: Snapshot = {
      sheetOrder: ['s'],
      styles,
      sheets: { s: { id: 's', name: 'S', cellData: { 0: { 0: { v: 1, s: 'bold' }, 1: { v: 2, s: { n: { pattern: '0%' }, bg: { rgb: '#ff0000' } } }, 2: { v: 3, s: { ht: 2, bd: { b: { s: 1 } } } } } } } },
    }
    const changes = diffWorkbooks(before, after, { align: true, styles: true }).sheets[0].changes
    expect(changes.map((c) => [c.address, c.styleParts])).toEqual([['A1', ['font']], ['B1', ['numberFormat', 'fill']], ['C1', ['border', 'alignment']]])
    expect(changes[1].beforeStyle).toContain('$#,##0.00')
    expect(changes.every((c) => !c.valueChanged && !c.formulaChanged)).toBe(true)
    // Styles are not compared unless asked for.
    expect(diffWorkbooks(before, after).identical).toBe(true)
  })

  it('matches a renamed sheet by its content when ids and names differ', () => {
    const before = sheetOf(table(10), 'Budget', 'sheet-1')
    const afterRows = table(10)
    afterRows[3][1] = 'changed'
    const after = sheetOf(afterRows, 'Budget 2027', 'sheet-9')
    const diff = diffWorkbooks(before, after, { align: true, sheetMatch: 'name' })
    expect(diff.sheets).toHaveLength(1)
    expect(diff.sheets[0]).toMatchObject({ name: 'Budget 2027', previousName: 'Budget', status: 'changed' })
    expect(diff.sheets[0].counts.changed).toBe(1)
  })

  it('aligns 100k cells per sheet quickly', () => {
    const before = Array.from({ length: 10_000 }, (_, r) => Array.from({ length: 10 }, (_, c): string | number | null => (c === 9 ? `=A${r + 1}+B${r + 1}` : r * 10 + c)))
    const after = before.map((row) => [...row])
    after.splice(5000, 0, Array.from({ length: 10 }, () => 'inserted'))
    after.splice(200, 1)
    // Formulas follow their rows, as they do in the app.
    after.forEach((row, r) => { if (row[0] !== 'inserted') row[9] = `=A${r + 1}+B${r + 1}` })
    after[7000][3] = -1
    const started = performance.now()
    const diff = diffWorkbooks(sheetOf(before), sheetOf(after), { align: true, styles: true })
    const elapsed = performance.now() - started
    const sheet = diff.sheets[0]
    expect(sheet.rows).toEqual({ inserted: [4999], deleted: [200] })
    expect(sheet.counts.changed).toBe(1)
    expect(elapsed).toBeLessThan(process.env.COMPARE_BENCH ? 2000 : 6000)
    if (process.env.COMPARE_BENCH) console.log(`compare 100k cells: ${elapsed.toFixed(0)} ms`)
  })
})

describe.runIf(process.env.COMPARE_BENCH)('compare benchmark (COMPARE_BENCH=1)', () => {
  it('stays fast when every row differs and with an inserted column', () => {
    const before = Array.from({ length: 10_000 }, (_, r) => Array.from({ length: 10 }, (_, c): string | number | null => r * 10 + c))
    const changed = before.map((row) => row.map((v) => (typeof v === 'number' ? v + 0.5 : v)))
    let started = performance.now()
    diffWorkbooks(sheetOf(before), sheetOf(changed), { align: true, styles: true })
    console.log(`compare 100k cells, all changed: ${(performance.now() - started).toFixed(0)} ms`)
    const widened = before.map((row) => [row[0], 'new', ...row.slice(1)])
    started = performance.now()
    const sheet = diffWorkbooks(sheetOf(before), sheetOf(widened), { align: true, styles: true }).sheets[0]
    console.log(`compare 100k cells, inserted column: ${(performance.now() - started).toFixed(0)} ms`)
    expect(sheet.columns).toEqual({ inserted: [1], deleted: [] })
  })
})
