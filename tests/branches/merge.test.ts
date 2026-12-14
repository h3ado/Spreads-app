import { describe, expect, it } from 'vitest'
import { shiftFormula, axisChanges } from '../../src/branches/formula-shift'
import { cellFromText, type MergeCell, type MergeWorkbook, mergeWorkbooks, resolveAll } from '../../src/branches/merge'

type Cells = Record<string, string | number>

/** A1-addressed cells; text starting with "=" is a formula. */
function cells(map: Cells): Record<string, Record<string, MergeCell>> {
  const out: Record<string, Record<string, MergeCell>> = {}
  for (const [address, value] of Object.entries(map)) {
    const m = /^([A-Z]+)(\d+)$/.exec(address)!
    const column = m[1].split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1
    const row = Number(m[2]) - 1
    ;(out[row] ??= {})[column] = typeof value === 'string' && value.startsWith('=') ? { f: value } : { v: value, t: typeof value === 'number' ? 2 : 1 }
  }
  return out
}

function book(sheets: Array<{ id: string; name: string; cells?: Cells }>, resources: MergeWorkbook['resources'] = []): MergeWorkbook {
  return {
    id: 'wb',
    name: 'Book',
    sheetOrder: sheets.map((s) => s.id),
    sheets: Object.fromEntries(sheets.map((s) => [s.id, { id: s.id, name: s.name, rowCount: 100, columnCount: 20, cellData: cells(s.cells ?? {}) }])),
    styles: {},
    resources,
  }
}

/** The merged cell at an A1 address: its formula, else its value. */
function at(result: { merged: MergeWorkbook }, sheetId: string, address: string): unknown {
  const m = /^([A-Z]+)(\d+)$/.exec(address)!
  const column = m[1].split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0) - 1
  const cell = result.merged.sheets?.[sheetId]?.cellData?.[Number(m[2]) - 1]?.[column]
  return cell?.f ?? cell?.v ?? null
}

describe('three-way merge: cells', () => {
  const base = book([{ id: 's1', name: 'Sheet1', cells: { A1: 1, B1: 2, C1: 3 } }])

  it('takes edits made on only one side, from either side', () => {
    const ours = book([{ id: 's1', name: 'Sheet1', cells: { A1: 1, B1: 20, C1: 3 } }])
    const theirs = book([{ id: 's1', name: 'Sheet1', cells: { A1: 10, B1: 2, C1: 3, D1: '=A1+B1' } }])
    const result = mergeWorkbooks(base, ours, theirs)
    expect(result.conflicts).toEqual([])
    expect(at(result, 's1', 'A1')).toBe(10)
    expect(at(result, 's1', 'B1')).toBe(20)
    expect(at(result, 's1', 'D1')).toBe('=A1+B1')
    expect(result.changes.map((c) => c.address)).toEqual(['A1', 'D1'])
  })

  it('accepts the same edit on both sides without a conflict', () => {
    const ours = book([{ id: 's1', name: 'Sheet1', cells: { A1: 7, B1: 2, C1: 3 } }])
    const theirs = book([{ id: 's1', name: 'Sheet1', cells: { A1: 7, B1: 2, C1: 3 } }])
    const result = mergeWorkbooks(base, ours, theirs)
    expect(result.conflicts).toEqual([])
    expect(result.changes).toEqual([])
    expect(at(result, 's1', 'A1')).toBe(7)
  })

  it('reports different edits of one cell as a conflict, resolved ours, theirs or by an edited value', () => {
    const ours = book([{ id: 's1', name: 'Sheet1', cells: { A1: 1, B1: 2, C1: 'mine' } }])
    const theirs = book([{ id: 's1', name: 'Sheet1', cells: { A1: 1, B1: 2, C1: '=A1*100' } }])
    const result = mergeWorkbooks(base, ours, theirs)
    expect(result.conflicts).toHaveLength(1)
    const conflict = result.conflicts[0]
    expect(conflict).toMatchObject({ kind: 'cell', sheet: 'Sheet1', address: 'C1', base: '3', ours: 'mine', theirs: '=A1*100', editable: true })
    expect(result.unresolved).toBe(1)
    expect(at(result, 's1', 'C1')).toBe('mine')
    expect(at(mergeWorkbooks(base, ours, theirs, { resolutions: { [conflict.id]: { pick: 'theirs' } } }), 's1', 'C1')).toBe('=A1*100')
    const edited = mergeWorkbooks(base, ours, theirs, { resolutions: { [conflict.id]: { pick: 'edit', text: '42' } } })
    expect(at(edited, 's1', 'C1')).toBe(42)
    expect(edited.unresolved).toBe(0)
    expect(at(mergeWorkbooks(base, ours, theirs, { resolutions: resolveAll(result.conflicts, 'theirs') }), 's1', 'C1')).toBe('=A1*100')
  })

  it('merges formatting and content of one cell separately', () => {
    const styled = (s: MergeCell['s']): MergeWorkbook => {
      const wb = book([{ id: 's1', name: 'Sheet1', cells: { A1: 1 } }])
      wb.sheets!.s1!.cellData![0]![0]!.s = s
      return wb
    }
    const b = styled(null)
    const ours = styled({ bl: 1 })
    const theirs = book([{ id: 's1', name: 'Sheet1', cells: { A1: 5 } }])
    const result = mergeWorkbooks(b, ours, theirs)
    expect(result.conflicts).toEqual([])
    const cell = result.merged.sheets!.s1!.cellData![0]![0]!
    expect(cell.v).toBe(5)
    expect(result.merged.styles![cell.s as string]).toEqual({ bl: 1 })
  })

  it('parses an edited value as a number, boolean, formula or text', () => {
    expect(cellFromText('3.5')).toEqual({ v: 3.5, t: 2 })
    expect(cellFromText('=SUM(A1:A2)')).toEqual({ f: '=SUM(A1:A2)' })
    expect(cellFromText('TRUE')).toEqual({ v: 1, t: 3 })
    expect(cellFromText('<b>hi</b>')).toEqual({ v: '<b>hi</b>', t: 1 })
  })
})

describe('three-way merge: inserted rows', () => {
  it('moves the other side\'s edits and formulas with rows inserted on one side', () => {
    const base = book([{ id: 's1', name: 'Data', cells: { A1: 'a', A2: 'b', A3: 'c', A4: 'd', A5: 'e', B1: 1, B2: 2, B3: 3, B4: 4, B5: 5, B6: '=SUM(B1:B5)' } }])
    // Branch: a row inserted at row 3 (Univer moved the cells below and grew the SUM).
    const theirs = book([{ id: 's1', name: 'Data', cells: { A1: 'a', A2: 'b', A3: 'new', B3: 99, A4: 'c', A5: 'd', A6: 'e', B1: 1, B2: 2, B4: 3, B5: 4, B6: 5, B7: '=SUM(B1:B6)' } }])
    // Main: B4 edited, and a new formula pointing below the insert.
    const ours = book([{ id: 's1', name: 'Data', cells: { A1: 'a', A2: 'b', A3: 'c', A4: 'd', A5: 'e', B1: 1, B2: 2, B3: 3, B4: 40, B5: 5, B6: '=SUM(B1:B5)', C5: '=B5*2' } }])
    const result = mergeWorkbooks(base, ours, theirs)
    expect(result.conflicts).toEqual([])
    expect(result.notes).toEqual([])
    expect(at(result, 's1', 'A3')).toBe('new')
    expect(at(result, 's1', 'B3')).toBe(99)
    expect(at(result, 's1', 'B5')).toBe(40)
    expect(at(result, 's1', 'B7')).toBe('=SUM(B1:B6)')
    expect(at(result, 's1', 'C6')).toBe('=B6*2')
    expect(result.changes.some((c) => c.text === 'Row inserted')).toBe(true)
  })

  it('treats a row deleted on one side and edited on the other as a conflict', () => {
    const base = book([{ id: 's1', name: 'S', cells: { A1: 'x', A2: 'y', A3: 'z', B1: 1, B2: 2, B3: 3 } }])
    const theirs = book([{ id: 's1', name: 'S', cells: { A1: 'x', A2: 'z', B1: 1, B2: 3 } }])
    const ours = book([{ id: 's1', name: 'S', cells: { A1: 'x', A2: 'y', A3: 'z', B1: 1, B2: 22, B3: 3 } }])
    const result = mergeWorkbooks(base, ours, theirs)
    expect(result.conflicts.map((c) => [c.kind, c.ours, c.theirs])).toEqual([['row', 'edited', 'deleted']])
    expect(at(result, 's1', 'B2')).toBe(22)
    const deleted = mergeWorkbooks(base, ours, theirs, { resolutions: { [result.conflicts[0].id]: { pick: 'theirs' } } })
    expect(at(deleted, 's1', 'A2')).toBe('z')
  })

  it('applies a deletion when the other side left the row alone', () => {
    const base = book([{ id: 's1', name: 'S', cells: { A1: 'x', A2: 'y', A3: 'z', C1: '=A3' } }])
    const theirs = book([{ id: 's1', name: 'S', cells: { A1: 'x', A2: 'z', C1: '=A2' } }])
    const ours = book([{ id: 's1', name: 'S', cells: { A1: 'x', A2: 'y', A3: 'z', C1: '=A3', D3: 'new' } }])
    const result = mergeWorkbooks(base, ours, theirs)
    expect(result.conflicts).toEqual([])
    expect(at(result, 's1', 'A2')).toBe('z')
    expect(at(result, 's1', 'D2')).toBe('new')
    expect(at(result, 's1', 'C1')).toBe('=A2')
  })

  it('falls back to cell-by-cell comparison and says so when rows cannot be lined up', () => {
    const base = book([{ id: 's1', name: 'S', cells: { A1: 1, A2: 2, A3: 3 } }])
    const theirs = book([{ id: 's1', name: 'S', cells: { A1: 'p', A2: 'q', A3: 'r', A4: 's' } }])
    const ours = book([{ id: 's1', name: 'S', cells: { A1: 1, A2: 2, A3: 3 } }])
    const result = mergeWorkbooks(base, ours, theirs)
    expect(result.notes.join(' ')).toMatch(/could not be lined up/)
    expect(at(result, 's1', 'A4')).toBe('s')
  })
})

describe('three-way merge: sheets', () => {
  const base = book([{ id: 's1', name: 'One', cells: { A1: 1 } }, { id: 's2', name: 'Two', cells: { A1: 2 } }])

  it('adds sheets from either side and keeps the order', () => {
    const ours = book([{ id: 's1', name: 'One', cells: { A1: 1 } }, { id: 's2', name: 'Two', cells: { A1: 2 } }, { id: 'o3', name: 'Mine' }])
    const theirs = book([{ id: 's1', name: 'One', cells: { A1: 1 } }, { id: 't3', name: 'Theirs', cells: { B2: 5 } }, { id: 's2', name: 'Two', cells: { A1: 2 } }])
    const result = mergeWorkbooks(base, ours, theirs)
    expect(result.conflicts).toEqual([])
    expect(result.merged.sheetOrder).toEqual(['s1', 't3', 's2', 'o3'])
    expect(at(result, 't3', 'B2')).toBe(5)
  })

  it('renames a duplicate name from the branch', () => {
    const ours = book([...[{ id: 's1', name: 'One', cells: { A1: 1 } }, { id: 's2', name: 'Two', cells: { A1: 2 } }], { id: 'o3', name: 'New' }])
    const theirs = book([...[{ id: 's1', name: 'One', cells: { A1: 1 } }, { id: 's2', name: 'Two', cells: { A1: 2 } }], { id: 't3', name: 'New', cells: { A1: 9 } }])
    const result = mergeWorkbooks(base, ours, theirs, { theirsLabel: 'what-if' })
    expect(result.merged.sheets!.t3!.name).toBe('New (what-if)')
  })

  it('renames, and rewrites the other side\'s formulas to the new name', () => {
    const b = book([{ id: 's1', name: 'One', cells: { A1: 1 } }, { id: 's2', name: 'Two', cells: { A1: 2 } }])
    const ours = book([{ id: 's1', name: 'One', cells: { A1: 1, B1: '=Two!A1*2' } }, { id: 's2', name: 'Two', cells: { A1: 2 } }])
    const theirs = book([{ id: 's1', name: 'One', cells: { A1: 1 } }, { id: 's2', name: 'Totals 2026', cells: { A1: 2 } }])
    const result = mergeWorkbooks(b, ours, theirs)
    expect(result.merged.sheets!.s2!.name).toBe('Totals 2026')
    expect(at(result, 's1', 'B1')).toBe("='Totals 2026'!A1*2")
  })

  it('conflicts on two different new names; Edit gives a third', () => {
    const ours = book([{ id: 's1', name: 'Mine', cells: { A1: 1 } }, { id: 's2', name: 'Two', cells: { A1: 2 } }])
    const theirs = book([{ id: 's1', name: 'Theirs', cells: { A1: 1 } }, { id: 's2', name: 'Two', cells: { A1: 2 } }])
    const result = mergeWorkbooks(base, ours, theirs)
    expect(result.conflicts.map((c) => c.kind)).toEqual(['sheet-name'])
    const edited = mergeWorkbooks(base, ours, theirs, { resolutions: { [result.conflicts[0].id]: { pick: 'edit', text: 'Agreed' } } })
    expect(edited.merged.sheets!.s1!.name).toBe('Agreed')
  })

  it('deletes a sheet the other side left alone; deleting an edited sheet is a conflict', () => {
    const theirs = book([{ id: 's1', name: 'One', cells: { A1: 1 } }])
    const untouched = mergeWorkbooks(base, base, theirs)
    expect(untouched.merged.sheetOrder).toEqual(['s1'])
    expect(untouched.changes.map((c) => c.text)).toContain('Sheet "Two" deleted')
    const ours = book([{ id: 's1', name: 'One', cells: { A1: 1 } }, { id: 's2', name: 'Two', cells: { A1: 22 } }])
    const conflicted = mergeWorkbooks(base, ours, theirs)
    expect(conflicted.conflicts.map((c) => [c.kind, c.ours, c.theirs])).toEqual([['sheet', 'edited', 'deleted']])
    expect(conflicted.merged.sheetOrder).toEqual(['s1', 's2'])
    const gone = mergeWorkbooks(base, ours, theirs, { resolutions: { [conflicted.conflicts[0].id]: { pick: 'theirs' } } })
    expect(gone.merged.sheetOrder).toEqual(['s1'])
  })

  it('keeps a sheet deleted on our side deleted when the branch did not change it', () => {
    const ours = book([{ id: 's1', name: 'One', cells: { A1: 1 } }])
    const result = mergeWorkbooks(base, ours, base)
    expect(result.merged.sheetOrder).toEqual(['s1'])
    expect(result.conflicts).toEqual([])
  })
})

describe('three-way merge: resources', () => {
  const names = (map: Record<string, { name: string; formulaOrRefString: string }>) => ({ name: 'SHEET_DEFINED_NAME_PLUGIN', data: JSON.stringify(Object.fromEntries(Object.entries(map).map(([id, v]) => [id, { id, localSheetId: 'AllDefaultWorkbook', ...v }]))) })
  const one = [{ id: 's1', name: 'S' }]

  it('merges defined names entry by entry', () => {
    const base = book(one, [names({ n1: { name: 'Rate', formulaOrRefString: '0.1' }, n2: { name: 'Tax', formulaOrRefString: '0.2' } })])
    const ours = book(one, [names({ n1: { name: 'Rate', formulaOrRefString: '0.15' }, n2: { name: 'Tax', formulaOrRefString: '0.2' } })])
    const theirs = book(one, [names({ n1: { name: 'Rate', formulaOrRefString: '0.1' }, n2: { name: 'Tax', formulaOrRefString: '0.25' }, n3: { name: 'Fee', formulaOrRefString: 'S!$A$1' } })])
    const result = mergeWorkbooks(base, ours, theirs)
    expect(result.conflicts).toEqual([])
    const merged = JSON.parse(result.merged.resources!.find((r) => r.name === 'SHEET_DEFINED_NAME_PLUGIN')!.data)
    expect(Object.values(merged).map((n) => [(n as { name: string }).name, (n as { formulaOrRefString: string }).formulaOrRefString])).toEqual([['Rate', '0.15'], ['Tax', '0.25'], ['Fee', 'S!$A$1']])
  })

  it('conflicts on one defined name changed differently', () => {
    const base = book(one, [names({ n1: { name: 'Rate', formulaOrRefString: '0.1' } })])
    const ours = book(one, [names({ n1: { name: 'Rate', formulaOrRefString: '0.2' } })])
    const theirs = book(one, [names({ n1: { name: 'Rate', formulaOrRefString: '0.3' } })])
    const result = mergeWorkbooks(base, ours, theirs)
    expect(result.conflicts.map((c) => [c.kind, c.label])).toEqual([['entry', 'Defined name "Rate"']])
  })

  it('merges keyed rules per sheet (data validation) and drops rules of deleted sheets', () => {
    const dv = (rules: Record<string, Array<{ uid: string; formula1: string }>>) => ({ name: 'SHEET_DATA_VALIDATION_PLUGIN', data: JSON.stringify(rules) })
    const sheets = [{ id: 's1', name: 'S' }, { id: 's2', name: 'T' }]
    const base = book(sheets, [dv({ s1: [{ uid: 'a', formula1: '1' }], s2: [{ uid: 'c', formula1: '3' }] })])
    const ours = book(sheets, [dv({ s1: [{ uid: 'a', formula1: '1' }, { uid: 'b', formula1: '2' }], s2: [{ uid: 'c', formula1: '3' }] })])
    const theirs = book([{ id: 's1', name: 'S' }], [dv({ s1: [{ uid: 'a', formula1: '9' }] })])
    const result = mergeWorkbooks(base, ours, theirs)
    expect(result.conflicts).toEqual([])
    expect(JSON.parse(result.merged.resources!.find((r) => r.name === 'SHEET_DATA_VALIDATION_PLUGIN')!.data)).toEqual({ s1: [{ uid: 'a', formula1: '9' }, { uid: 'b', formula1: '2' }] })
  })

  it('merges unknown resources as a whole and conflicts when both changed them', () => {
    const r = (value: unknown) => ({ name: 'SHEET_SOMETHING_PLUGIN', data: JSON.stringify(value) })
    const base = book(one, [r({ x: 1 })])
    expect(mergeWorkbooks(base, base, book(one, [r({ x: 2 })])).merged.resources).toEqual([r({ x: 2 })])
    expect(mergeWorkbooks(base, book(one, [r({ x: 3 })]), base).merged.resources).toEqual([r({ x: 3 })])
    const result = mergeWorkbooks(base, book(one, [r({ x: 3 })]), book(one, [r({ x: 2 })]))
    expect(result.conflicts.map((c) => [c.kind, c.id])).toEqual([['resource', 'resource:SHEET_SOMETHING_PLUGIN']])
    expect(mergeWorkbooks(base, book(one, [r({ x: 3 })]), book(one, [r({ x: 2 })]), { resolutions: { 'resource:SHEET_SOMETHING_PLUGIN': { pick: 'theirs' } } }).merged.resources).toEqual([r({ x: 2 })])
  })

  it('keeps our branches resource and merges notes per cell', () => {
    const notes = (n: object) => ({ name: 'SHEET_NOTE_PLUGIN', data: JSON.stringify(n) })
    const base = book([{ id: 's1', name: 'S', cells: { A1: 1, A2: 2 } }], [{ name: 'SHEET_BRANCHES_PLUGIN', data: '{"base":1}' }])
    const ours = book([{ id: 's1', name: 'S', cells: { A1: 1, A2: 2 } }], [{ name: 'SHEET_BRANCHES_PLUGIN', data: '{"ours":1}' }])
    const theirs = book([{ id: 's1', name: 'S', cells: { A1: 1, A2: 2 } }], [{ name: 'SHEET_BRANCHES_PLUGIN', data: '{"theirs":1}' }, notes({ s1: { 1: { 0: { id: 'n', row: 1, col: 0, note: 'check' } } } })])
    const result = mergeWorkbooks(base, ours, theirs)
    expect(result.merged.resources!.find((r) => r.name === 'SHEET_BRANCHES_PLUGIN')!.data).toBe('{"ours":1}')
    expect(JSON.parse(result.merged.resources!.find((r) => r.name === 'SHEET_NOTE_PLUGIN')!.data)).toEqual({ s1: { 1: { 0: { id: 'n', row: 1, col: 0, note: 'check' } } } })
  })
})

describe('formula references through inserts and removals', () => {
  const context = { homeSheetId: 's1', sheets: [{ id: 's1', name: 'Data' }, { id: 's2', name: 'My sheet' }] }
  it('moves A1 references and ranges, on the same sheet or named ones, and leaves strings alone', () => {
    const insert = [{ kind: 'insert' as const, axis: 'row' as const, sheetId: 's1', at: 2, count: 1 }]
    expect(shiftFormula('=SUM(B1:B5)+B5+"B5"+$C$9', insert, context)).toBe('=SUM(B1:B6)+B6+"B5"+$C$10')
    expect(shiftFormula('=Data!A3+\'My sheet\'!A3+LOG10(A3)', insert, context)).toBe('=Data!A4+\'My sheet\'!A3+LOG10(A4)')
    const remove = [{ kind: 'remove' as const, axis: 'column' as const, sheetId: 's2', at: 0, count: 1 }]
    expect(shiftFormula("='My sheet'!A1+'My sheet'!B1", remove, context)).toBe("='My sheet'!#REF!+'My sheet'!A1")
  })

  it('turns a merged sequence into joined inserts and removals', () => {
    expect(axisChanges([{ inSide: true, inMerged: true }, { inSide: false, inMerged: true }, { inSide: false, inMerged: true }, { inSide: true, inMerged: false }, { inSide: true, inMerged: true }], 'row', 's')).toEqual([
      { kind: 'insert', axis: 'row', sheetId: 's', at: 1, count: 2 },
      { kind: 'remove', axis: 'row', sheetId: 's', at: 3, count: 1 },
    ])
  })
})
