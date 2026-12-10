import { describe, expect, it } from 'vitest'
import { cellContent, diffWorkbooks, displayContent, type Snapshot } from '../../src/workbook/diff'

const book = (sheets: Record<string, { name: string; cells: Record<string, unknown> }>, order = Object.keys(sheets)): Snapshot => ({
  sheetOrder: order,
  sheets: Object.fromEntries(Object.entries(sheets).map(([id, sheet]) => {
    const cellData: Record<number, Record<number, unknown>> = {}
    for (const [address, cell] of Object.entries(sheet.cells)) {
      const m = /^([A-Z])(\d+)$/.exec(address)!
      ;(cellData[Number(m[2]) - 1] ??= {})[m[1].charCodeAt(0) - 65] = cell
    }
    return [id, { id, name: sheet.name, cellData }]
  })) as Snapshot['sheets'],
})

describe('workbook diff', () => {
  it('finds added, removed and changed cells by value and formula', () => {
    const before = book({ s1: { name: 'Data', cells: { A1: { v: 1, t: 2 }, A2: { v: 'x', t: 1 }, B1: { f: '=A1*2', v: 2 }, C3: { v: 5 } } } })
    const after = book({ s1: { name: 'Data', cells: { A1: { v: 1, t: 2 }, A2: { v: 'y', t: 1 }, B1: { f: '=A1*3', v: 2 }, D4: { v: 7 } } } })
    const diff = diffWorkbooks(before, after)
    expect(diff.identical).toBe(false)
    expect(diff.counts).toEqual({ added: 1, removed: 1, changed: 2 })
    const sheet = diff.sheets[0]
    expect(sheet.status).toBe('changed')
    expect(sheet.changes.map((c) => `${c.kind}:${c.address}`)).toEqual(['changed:B1', 'changed:A2', 'removed:C3', 'added:D4'])
    const b1 = sheet.changes[0]
    expect(b1.formulaChanged).toBe(true)
    expect(b1.valueChanged).toBe(false)
    expect(displayContent(b1.after)).toBe('=A1*3')
  })

  it('matches sheets by id, then by name, and reports added/removed/renamed sheets', () => {
    const before = book({ a: { name: 'One', cells: { A1: { v: 1 } } }, b: { name: 'Two', cells: {} }, c: { name: 'Gone', cells: { A1: { v: 3 } } } })
    const after = book({ a: { name: 'Uno', cells: { A1: { v: 1 } } }, x: { name: 'Two', cells: {} }, n: { name: 'New', cells: { B2: { v: 'hi' } } } })
    const diff = diffWorkbooks(before, after)
    const byName = Object.fromEntries(diff.sheets.map((s) => [s.name, s]))
    expect(byName.Uno.status).toBe('changed')
    expect(byName.Uno.previousName).toBe('One')
    expect(byName.Two.status).toBe('unchanged')
    expect(byName.New.status).toBe('added')
    expect(byName.New.counts.added).toBe(1)
    expect(byName.Gone.status).toBe('removed')
    expect(byName.Gone.counts.removed).toBe(1)
  })

  it('reads rich text, booleans and tolerates float noise', () => {
    expect(cellContent({ p: { body: { dataStream: 'Hello\r\n' } } })).toEqual({ value: 'Hello', formula: null })
    expect(cellContent({ v: 1, t: 3 })).toEqual({ value: true, formula: null })
    expect(cellContent({})).toBeNull()
    const diff = diffWorkbooks(book({ s: { name: 'S', cells: { A1: { v: 0.1 + 0.2 } } } }), book({ s: { name: 'S', cells: { A1: { v: 0.3 } } } }))
    expect(diff.identical).toBe(true)
  })

  it('compares shared-formula cells by value and formula group', () => {
    const before = book({ s: { name: 'S', cells: { A2: { si: 'f1', v: 4 } } } })
    const after = book({ s: { name: 'S', cells: { A2: { si: 'f1', v: 5 } } } })
    const diff = diffWorkbooks(before, after)
    expect(diff.sheets[0].changes[0]).toMatchObject({ kind: 'changed', valueChanged: true, formulaChanged: false })
    expect(displayContent(diff.sheets[0].changes[0].after)).toBe('5')
  })

  it('caps the listed changes but keeps exact counts', () => {
    const cells: Record<string, unknown> = {}
    for (let i = 1; i <= 9; i++) cells[`A${i}`] = { v: i }
    const diff = diffWorkbooks(book({ s: { name: 'S', cells: {} } }), book({ s: { name: 'S', cells } }), { maxChanges: 3 })
    expect(diff.sheets[0].changes).toHaveLength(3)
    expect(diff.sheets[0].truncated).toBe(true)
    expect(diff.counts.added).toBe(9)
  })
})
