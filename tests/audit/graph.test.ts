import { ISuperTableService } from '@univerjs/engine-formula'
import { afterEach, describe, expect, it } from 'vitest'
import { type FormulaEntry, ReferenceGraph } from '../../src/audit/graph'
import { area, at, cellText, createRig, rangeText, type Rig, UNIT } from './helpers'

let rig: Rig
afterEach(() => rig?.dispose())

describe('reference graph, pure', () => {
  const entry = (cell: string, ranges: string[], extra: Partial<FormulaEntry> = {}): FormulaEntry => ({ ...at(cell), ranges: ranges.map((r) => area(r)), ...extra })
  const graph = new ReferenceGraph([
    entry('B1', ['A1']),
    entry('C1', ['B1', 'A1:A3']),
    entry('D1', ['C1']),
    entry('E1', ['F1']),
    entry('F1', ['E1']),
    entry('G1', ['G1']),
    entry('H1', [], { dynamic: [area('A2')] }),
    entry('H2', [], { untraced: true }),
    entry('J1', []),
    entry('K1', ['J3']),
  ], [{ ...at('J1'), range: area('J1:J3') }])

  it('lists direct precedents and dependents', () => {
    expect(graph.precedents(at('C1')).map(rangeText)).toEqual(['B1', 'A1:A3'])
    expect(graph.dependents(at('A1')).map(cellText)).toEqual(['B1', 'C1'])
    expect(graph.dependents(at('A2')).map(cellText)).toEqual(['C1', 'H1'])
    expect(graph.precedents(at('A1'))).toEqual([])
  })

  it('walks levels in both directions', () => {
    const up = graph.tracePrecedents([at('D1')])
    expect(up.edges.map((e) => `${e.level}:${rangeText(e.from)}>${cellText(e.to)}`)).toEqual(['1:C1>D1', '2:B1>C1', '2:A1:A3>C1', '3:A1>B1'])
    const down = graph.traceDependents([at('A1')])
    expect(down.edges.map((e) => `${e.level}:${rangeText(e.from)}>${cellText(e.to)}`)).toEqual(['1:A1>B1', '1:A1>C1', '2:B1>C1', '2:C1>D1'])
    expect(graph.tracePrecedents([at('D1')], 1).edges).toHaveLength(1)
  })

  it('terminates on cycles and self-references', () => {
    expect(graph.tracePrecedents([at('E1')]).edges.map((e) => `${rangeText(e.from)}>${cellText(e.to)}`)).toEqual(['F1>E1', 'E1>F1'])
    expect(graph.traceDependents([at('E1')]).edges.map((e) => cellText(e.to))).toEqual(['F1', 'E1'])
    expect(graph.tracePrecedents([at('G1')]).edges).toHaveLength(1)
    expect(graph.traceDependents([at('G1')]).edges).toHaveLength(1)
  })

  it('keeps dynamic references apart and reports the unresolved ones', () => {
    expect(graph.precedents(at('H1'))).toEqual([{ ...area('A2'), kind: 'dynamic' }])
    expect(graph.dynamicInfo(at('H1'))).toEqual({ dynamic: true, untraced: false })
    expect(graph.dynamicInfo(at('H2'))).toEqual({ dynamic: true, untraced: true })
    expect(graph.tracePrecedents([at('H2')]).untraced.map(cellText)).toEqual(['H2'])
    expect(graph.traceDependents([at('A2')]).edges.find((e) => cellText(e.to) === 'H1')?.from.kind).toBe('dynamic')
  })

  it('treats a spilled cell as produced by the spilling formula', () => {
    expect(graph.precedents(at('J3'))).toEqual([{ ...area('J1'), kind: 'spill' }])
    expect(graph.dependents(at('J1')).map(cellText)).toEqual(['K1'])
    expect(graph.dependents(at('J3')).map(cellText)).toEqual(['K1'])
    // K1 reads J3, which J1 produces: J1 is a second-level precedent.
    expect(graph.tracePrecedents([at('K1')]).edges.map((e) => `${e.level}:${rangeText(e.from)}`)).toEqual(['1:J3'])
    expect(graph.spillOf(at('J2'))?.column).toBe(9)
  })

  it('stops at the limit and says so', () => {
    const result = graph.traceDependents([at('A1')], Infinity, 2)
    expect(result.edges).toHaveLength(2)
    expect(result.truncated).toBe(true)
  })

  it('finds formulas inside a range', () => {
    expect(graph.formulasIn(area('A1:D5')).map(cellText)).toEqual(['B1', 'C1', 'D1'])
  })
})

describe('reference graph from the engine', () => {
  it('resolves every kind of static reference', async () => {
    rig = createRig()
    await rig.set({ A1: 5 }, 's2')
    await rig.set({
      A1: 1, A2: 2, A3: 3,
      B1: '=A1+$A$2', B2: '=A$1*$A2', B3: '=SUM(A:A)', B4: '=SUM(3:3)', B5: "='My Data'!A1*2", B6: "=SUM('My Data'!A1:B2,A1)",
      B7: '=LET(x,A1,y,A2,x+y)', B8: '=LAMBDA(a,a*2)(A3)', B9: '=SUM(A1:A3*{1;2;3})', B10: '=1+2',
    })
    expect(await rig.precedents('B1')).toEqual(['A1', 'A2'])
    expect(await rig.precedents('B2')).toEqual(['A1', 'A2'])
    // Whole columns and rows are clipped to the sheet.
    expect(await rig.precedents('B3')).toEqual(['A1:A200'])
    expect(await rig.precedents('B4')).toEqual(['A3:AD3'])
    expect(await rig.precedents('B5')).toEqual(['My Data!A1'])
    expect(await rig.precedents('B6')).toEqual(['A1', 'My Data!A1:B2'])
    // LET and LAMBDA parameters are not references.
    expect(await rig.precedents('B7')).toEqual(['A1', 'A2'])
    expect(await rig.precedents('B8')).toEqual(['A3'])
    expect(await rig.precedents('B9')).toEqual(['A1:A3'])
    expect(await rig.precedents('B10')).toEqual([])
    expect(await rig.dependents('A1')).toEqual(['B1', 'B2', 'B3', 'B6', 'B7', 'B9'])
    expect(await rig.dependents('A1', 1, 's2')).toEqual(['B5', 'B6'])
  })

  it('resolves defined names and table references to their ranges', async () => {
    rig = createRig()
    const workbook = rig.engine.univerAPI.getActiveWorkbook()!
    workbook.insertDefinedName('TaxRate', 'Sheet1!$A$1')
    workbook.insertDefinedName('Inputs', "'My Data'!$A$1:$B$2")
    rig.injector.get(ISuperTableService).registerTable(UNIT, 'Sales', {
      sheetId: 's1',
      range: { startRow: 9, endRow: 12, startColumn: 3, endColumn: 4 },
      titleMap: { Region: 0, Amount: 1 },
    })
    await rig.set({ A1: 0.2, D10: 'Region', E10: 'Amount', E11: 10, E12: 20, E13: 30, B1: '=TaxRate*100', B2: '=SUM(Inputs)', B3: '=SUM(Sales[Amount])' })
    expect(await rig.precedents('B1')).toEqual(['A1'])
    expect(await rig.precedents('B2')).toEqual(['My Data!A1:B2'])
    expect(await rig.precedents('B3')).toEqual(['E11:E13'])
    expect(rig.engine.get('B3')).toBe(60)
    expect(await rig.dependents('E12')).toEqual(['B3'])
  })

  it('follows spills: reading a spilled cell depends on the spilling formula', async () => {
    rig = createRig()
    await rig.set({ D1: '=SEQUENCE(3)', E1: '=D3*2', E2: '=E1+1' })
    expect(await rig.precedents('E1')).toEqual(['D3'])
    expect(await rig.dependents('D1')).toEqual(['E1'])
    expect(await rig.precedents('D3')).toEqual(['D1#'])
    expect(await rig.dependents('D1', 5)).toEqual(['E1', 'E2'])
    // All levels up from E2: E1, then D3, then the formula that spills into D3.
    const all = await rig.trace('E2', 'precedents', 9)
    expect(all.edges.map((e) => `${e.level}:${rangeText(e.from)}`)).toEqual(['1:E1', '2:D3'])
  })

  it('resolves OFFSET and INDIRECT from the last calculation, and reports what it cannot', async () => {
    rig = createRig()
    await rig.set({ A1: 1, A2: 2, A3: 3, C1: 'A3', B1: '=OFFSET(A1,1,0)', B2: '=INDIRECT("A3")', B3: '=INDIRECT(C1)', B4: '=INDIRECT("nonsense")', B5: '=SUM(OFFSET(A1,0,0,3,1))' })
    expect(await rig.precedents('B1')).toEqual(['A1', 'A2~'])
    expect(await rig.precedents('B2')).toEqual(['A3~'])
    expect(await rig.precedents('B3')).toEqual(['A3~', 'C1'])
    expect(await rig.precedents('B5')).toEqual(['A1', 'A1:A3~'])
    expect((await rig.trace('B4', 'precedents')).untraced.map(cellText)).toEqual(['B4'])
    expect((await rig.trace('B1', 'precedents')).untraced).toEqual([])
    expect(await rig.dependents('A3')).toEqual(['B2', 'B3', 'B5'])
    // The target moves with the value it is computed from.
    await rig.set({ C1: 'A2' })
    expect(await rig.precedents('B3')).toEqual(['A2~', 'C1'])
  })

  it('walks all levels across sheets and survives a circular reference', async () => {
    rig = createRig()
    await rig.set({ A1: 1, A2: '=A1+1' }, 's2')
    await rig.set({ A1: "='My Data'!A2*2", A2: '=A1+1', A3: '=A2+A1', F1: '=F2', F2: '=F1+1' })
    expect(await rig.precedents('A3', 9)).toEqual(['A1', 'A2', 'My Data!A1', 'My Data!A2'])
    expect(await rig.dependents('A1', 9, 's2')).toEqual(['A1', 'A2', 'A3', 'My Data!A2'])
    expect(await rig.precedents('F1', 9)).toEqual(['F1', 'F2'])
    expect(await rig.dependents('F1', 9)).toEqual(['F1', 'F2'])
  })

  it('covers array formulas and shared (filled) formulas', async () => {
    rig = createRig()
    await rig.set({ A1: 1, A2: 2, A3: 3, B1: 10, B2: 20, B3: 30 })
    const sheet = rig.engine.univerAPI.getActiveWorkbook()!.getActiveSheet()
    // One formula stored once and shared down the column, as a fill does.
    sheet.getRange('C1:C3').setValues([[{ f: '=A1*B1', si: 'shared1' }], [{ si: 'shared1' }], [{ si: 'shared1' }]] as never)
    await rig.set({ D1: '=SUM(A1:A3*B1:B3)' })
    expect(await rig.precedents('C1')).toEqual(['A1', 'B1'])
    expect(await rig.precedents('C3')).toEqual(['A3', 'B3'])
    expect(await rig.precedents('D1')).toEqual(['A1:A3', 'B1:B3'])
    expect(await rig.dependents('B3')).toEqual(['C3', 'D1'])
  })

  it('rebuilds after an edit and not otherwise', async () => {
    rig = createRig()
    await rig.set({ A1: 1, B1: '=A1' })
    const first = await rig.audit.stats({ unitId: UNIT })
    expect(first.formulas).toBe(1)
    expect((await rig.audit.stats({ unitId: UNIT })).builds).toBe(first.builds)
    await rig.set({ B2: '=A1+B1' })
    const second = await rig.audit.stats({ unitId: UNIT })
    expect(second.formulas).toBe(2)
    expect(second.builds).toBe(first.builds + 1)
    expect(await rig.dependents('A1')).toEqual(['B1', 'B2'])
    expect(await rig.audit.formulasIn({ unitId: UNIT, range: area('A1:Z50') })).toEqual([at('B1'), at('B2')])
  })
})
