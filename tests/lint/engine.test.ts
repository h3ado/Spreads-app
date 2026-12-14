import { describe, expect, it } from 'vitest'
import { type LintCell, type LintContext, lintFormula, type LintProblem } from '../../src/lint/engine'
import type { LintRuleId } from '../../src/lint/rules'

type Grid = Record<string, string | number | boolean | null>

function at(ref: string): [number, number] {
  const m = /^([A-Z]+)(\d+)$/.exec(ref)!
  let column = 0
  for (const ch of m[1]) column = column * 26 + ch.charCodeAt(0) - 64
  return [Number(m[2]) - 1, column - 1]
}

function sheetOf(grid: Grid): Map<string, LintCell> {
  const cells = new Map<string, LintCell>()
  for (const [ref, raw] of Object.entries(grid)) {
    const [row, column] = at(ref)
    cells.set(`${row},${column}`, typeof raw === 'string' && raw.startsWith('=') ? { formula: raw, value: 0 } : { formula: null, value: raw })
  }
  return cells
}

const FUNCTIONS = new Set(['SUM', 'SUBTOTAL', 'VLOOKUP', 'HLOOKUP', 'MATCH', 'IF', 'INDEX', 'XLOOKUP', 'AVERAGE', 'ROUND', 'SEQUENCE', 'MAP', 'TEXTS.UPPER', 'MYFN', 'FIELDVALUE', 'ISBLANK', 'MAX', 'MIN', 'COUNT'])

function context(cellRef: string, grid: Grid, extra: Partial<LintContext> & { others?: Record<string, Grid> } = {}): LintContext {
  const cells = sheetOf(grid)
  const others = new Map(Object.entries(extra.others ?? {}).map(([name, g]) => [name.toUpperCase(), sheetOf(g)]))
  const [row, column] = at(cellRef)
  return {
    row,
    column,
    sheet: 'Sheet1',
    cell: (r, c) => cells.get(`${r},${c}`) ?? null,
    cellOn: (sheet, r, c) => {
      if (sheet.toUpperCase() === 'SHEET1') return cells.get(`${r},${c}`) ?? null
      const other = others.get(sheet.toUpperCase())
      return other ? other.get(`${r},${c}`) ?? null : undefined
    },
    functions: FUNCTIONS,
    names: new Set(['TAXRATE', 'DOUBLEIT']),
    ...extra,
  }
}

const rules = (problems: LintProblem[]) => problems.map((p) => p.rule)
const only = (rule: LintRuleId, text: string, ctx: LintContext) => lintFormula(text, ctx).filter((p) => p.rule === rule)

/** C2:C9 hold =SUM(A2:B2)-style row formulas. */
const rowSums: Grid = Object.fromEntries(Array.from({ length: 8 }, (_, i) => [`C${i + 2}`, `=SUM(A${i + 2}:B${i + 2})`]))
/** B11:D11 column totals over rows 2..10. */
const columnTotals: Grid = { B11: '=SUM(B2:B10)', C11: '=SUM(C2:C10)', E11: '=SUM(E2:E10)', F11: '=SUM(F2:F10)' }

describe('range-short', () => {
  it('flags a column total one row shorter than its neighbours and extends it', () => {
    const problems = only('range-short', '=SUM(D2:D9)', context('D11', columnTotals))
    expect(problems).toHaveLength(1)
    expect(problems[0].message).toMatch(/one row shorter/)
    expect(problems[0].fix?.text).toBe('=SUM(D2:D10)')
    expect(problems[0].fix?.label).toBe('Extend to D2:D10')
    expect('=SUM(D2:D9)'.slice(problems[0].start, problems[0].end)).toBe('D2:D9')
  })
  it('flags a longer range and shrinks it', () => {
    const [p] = only('range-short', '=SUM(D2:D11)', context('D12', { B12: '=SUM(B2:B10)', C12: '=SUM(C2:C10)' }))
    expect(p.message).toMatch(/longer/)
    expect(p.fix?.text).toBe('=SUM(D2:D10)')
  })
  it('flags a row formula one column short', () => {
    const grid: Grid = { D2: '=SUM(A2:C2)', D3: '=SUM(A3:C3)', D4: '=SUM(A4:C4)' }
    const [p] = only('range-short', '=SUM(A5:B5)', context('D5', grid))
    expect(p.fix?.text).toBe('=SUM(A5:C5)')
  })
  it('keeps the sheet prefix and anchors', () => {
    const grid: Grid = { B11: "=SUM('Q1 Data'!$B2:$B10)", C11: "=SUM('Q1 Data'!$B2:$B10)" }
    expect(only('range-short', "=SUM('Q1 Data'!$B2:$B10)", context('D11', grid))).toEqual([])
  })
  it('stays quiet for matching, unrelated or too different formulas', () => {
    expect(only('range-short', '=SUM(A10:B10)', context('C10', rowSums))).toEqual([])
    expect(only('range-short', '=SUM(C2:C9)', context('C10', rowSums))).toEqual([])
    expect(only('range-short', '=SUM(D2:D5)', context('D11', columnTotals))).toEqual([])
    expect(only('range-short', '=AVERAGE(D2:D9)', context('D11', columnTotals))).toEqual([])
    // A single neighbour is not a pattern.
    expect(only('range-short', '=SUM(D2:D9)', context('D11', { C11: '=SUM(C2:C10)' }))).toEqual([])
  })
  it('works on what Enter would commit (missing parenthesis)', () => {
    const [p] = only('range-short', '=SUM(D2:D9', context('D11', columnTotals))
    expect(p.fix?.text).toBe('=SUM(D2:D10)')
  })
})

describe('mixed-anchor', () => {
  const grid: Grid = { B2: 5, F1: 0.2, C3: '=B3*$F$1', C4: '=B4*$F$1', C5: '=B5*$F$1' }
  it('flags a relative reference where neighbours anchor the same cell', () => {
    const [p] = only('mixed-anchor', '=B2*F1', context('C2', grid))
    expect(p.fix?.text).toBe('=B2*$F$1')
    expect(p.fix?.label).toBe('Anchor as $F$1')
    expect('=B2*F1'.slice(p.start, p.end)).toBe('F1')
  })
  it('stays quiet when anchored like the neighbours or pointing elsewhere', () => {
    expect(lintFormula('=B2*$F$1', context('C2', grid))).toEqual([])
    expect(only('mixed-anchor', '=B2*G1', context('C2', grid))).toEqual([])
    expect(only('mixed-anchor', '=B2*$F1', context('C2', { C3: '=B3*$F1', C4: '=B4*$F1' }))).toEqual([])
  })
})

describe('hardcoded-number', () => {
  const grid: Grid = { C3: '=B3*$F$1', C4: '=B4*$F$1', C5: '=B5*$F$1', F1: 0.2 }
  it('flags a literal where the neighbours use a cell and suggests it', () => {
    const [p] = only('hardcoded-number', '=B2*0.2', context('C2', grid))
    expect(p.message).toMatch(/0\.2 is typed in/)
    expect(p.fix?.text).toBe('=B2*$F$1')
  })
  it('shifts a relative reference used by the neighbours', () => {
    const [p] = only('hardcoded-number', '=B2*0.2', context('C2', { C3: '=B3*E3', C4: '=B4*E4' }))
    expect(p.fix?.text).toBe('=B2*E2')
  })
  it('stays quiet without a pattern or when neighbours use the same number', () => {
    expect(only('hardcoded-number', '=B2*0.2', context('C2', {}))).toEqual([])
    expect(lintFormula('=B2*0.2', context('C2', { B2: 5, C3: '=B3*0.2', C4: '=B4*0.2' }))).toEqual([])
    expect(only('hardcoded-number', '=B2*0.2', context('C2', { C3: '=B3*$F$1:$F$2', C4: '=B4*$F$1:$F$2' }))).toEqual([])
  })
})

describe('sum-includes-total', () => {
  it('flags a range that includes the cell itself and shrinks it', () => {
    const [p] = only('sum-includes-total', '=SUM(B2:B10)', context('B10', {}))
    expect(p.message).toMatch(/circular/)
    expect(p.fix?.text).toBe('=SUM(B2:B9)')
  })
  it('flags a subtotal inside the range', () => {
    const grid: Grid = { B2: 1, B3: 2, B4: '=SUM(B2:B3)', B5: 4, B6: 5 }
    const [p] = only('sum-includes-total', '=SUM(B2:B6)', context('B7', grid))
    expect(p.message).toMatch(/B4, which is itself a sum/)
    expect(p.fix?.text).toBe('=SUM(B2:B3,B5:B6)')
  })
  it('shrinks when the subtotal is at the end', () => {
    const grid: Grid = { B2: 1, B3: 2, B4: '=SUM(B2:B3)' }
    expect(only('sum-includes-total', '=SUM(B2:B4)', context('B6', grid))[0].fix?.text).toBe('=SUM(B2:B3)')
  })
  it('leaves SUBTOTAL over SUBTOTALs alone, and sums of other columns', () => {
    expect(only('sum-includes-total', '=SUBTOTAL(9,B2:B6)', context('B7', { B4: '=SUBTOTAL(9,B2:B3)' }))).toEqual([])
    expect(only('sum-includes-total', '=SUM(B2:B6)', context('B7', { B4: '=SUM(C2:C3)' }))).toEqual([])
    expect(only('sum-includes-total', '=SUM(B2:B6)', context('B7', { B4: '=B2+B3' }))).toEqual([])
  })
  it('counts a SUM nested inside a SUBTOTAL range', () => {
    expect(only('sum-includes-total', '=SUBTOTAL(9,B2:B6)', context('B7', { B4: '=SUM(B2:B3)' }))).toHaveLength(1)
  })
})

describe('approx-lookup', () => {
  const unsorted: Grid = { A2: 'pear', A3: 'apple', A4: 'fig', B2: 1, B3: 2, B4: 3 }
  const sorted: Grid = { A2: 'apple', A3: 'fig', A4: 'pear', B2: 1, B3: 2, B4: 3 }
  it('flags VLOOKUP without FALSE over an unsorted column and adds FALSE', () => {
    const [p] = only('approx-lookup', '=VLOOKUP("fig",A2:B4,2)', context('D2', unsorted))
    expect(p.fix?.text).toBe('=VLOOKUP("fig",A2:B4,2,FALSE)')
    expect(p.fix?.label).toBe('Exact match (FALSE)')
  })
  it('replaces TRUE or 1 with FALSE', () => {
    expect(only('approx-lookup', '=VLOOKUP("fig",A2:B4,2,TRUE)', context('D2', unsorted))[0].fix?.text).toBe('=VLOOKUP("fig",A2:B4,2,FALSE)')
    expect(only('approx-lookup', '=vlookup("fig",A2:B4,2,1)', context('D2', unsorted))[0].fix?.text).toBe('=vlookup("fig",A2:B4,2,FALSE)')
  })
  it('handles MATCH and HLOOKUP', () => {
    expect(only('approx-lookup', '=MATCH("fig",A2:A4)', context('D2', unsorted))[0].fix?.text).toBe('=MATCH("fig",A2:A4,0)')
    expect(only('approx-lookup', '=MATCH("fig",A2:A4,1)', context('D2', unsorted))[0].fix?.text).toBe('=MATCH("fig",A2:A4,0)')
    const row: Grid = { A1: 30, B1: 10, C1: 20 }
    expect(only('approx-lookup', '=HLOOKUP(10,A1:C2,2)', context('E5', row))).toHaveLength(1)
  })
  it('reads other sheets', () => {
    expect(only('approx-lookup', "=VLOOKUP(1,'Price List'!A2:B4,2)", context('D2', {}, { others: { 'Price List': { A2: 3, A3: 1, A4: 2 } } }))).toHaveLength(1)
  })
  it('stays quiet for exact, sorted, empty and unknown ranges', () => {
    expect(only('approx-lookup', '=VLOOKUP("fig",A2:B4,2,FALSE)', context('D2', unsorted))).toEqual([])
    expect(only('approx-lookup', '=VLOOKUP("fig",A2:B4,2,0)', context('D2', unsorted))).toEqual([])
    expect(only('approx-lookup', '=VLOOKUP("fig",A2:B4,2,)', context('D2', unsorted))).toEqual([])
    expect(only('approx-lookup', '=VLOOKUP("fig",A2:B4,2)', context('D2', sorted))).toEqual([])
    expect(only('approx-lookup', '=MATCH("fig",A2:A4,-1)', context('D2', unsorted))).toEqual([])
    expect(only('approx-lookup', '=VLOOKUP("fig",Table1[#All],2)', context('D2', unsorted))).toEqual([])
    expect(only('approx-lookup', '=VLOOKUP(1,Nope!A2:B4,2)', context('D2', {}))).toEqual([])
  })
})

describe('empty-ref', () => {
  it('flags a single-cell reference to an empty cell (info)', () => {
    const [p] = only('empty-ref', '=A1*2', context('C1', {}))
    expect(p.severity).toBe('info')
    expect(p.message).toBe('A1 is empty.')
  })
  it('ignores ranges, filled cells, blank tests and functions that expect blanks', () => {
    expect(only('empty-ref', '=SUM(A1:A5)', context('C1', {}))).toEqual([])
    expect(only('empty-ref', '=A1*2', context('C1', { A1: 3 }))).toEqual([])
    expect(only('empty-ref', '=IF(A1="","",A1*2)', context('C1', {}))).toEqual([])
    expect(only('empty-ref', '=ISBLANK(A1)', context('C1', {}))).toEqual([])
    expect(only('empty-ref', '=ROW(A1)', context('C1', {}))).toEqual([])
    expect(only('empty-ref', '=A1:INDEX(A:A,3)', context('C1', {}))).toEqual([])
  })
  it('reads quoted sheet names and skips missing sheets', () => {
    expect(only('empty-ref', "='My Sheet'!B2", context('C1', {}, { others: { 'My Sheet': {} } }))).toHaveLength(1)
    expect(only('empty-ref', "='My Sheet'!B2", context('C1', {}, { others: { 'My Sheet': { B2: 'x' } } }))).toEqual([])
    expect(only('empty-ref', "='Nope'!B2", context('C1', {}))).toEqual([])
  })
})

describe('syntax', () => {
  it('reports missing parentheses at the open one, with a fix', () => {
    const [p] = only('unclosed', '=SUM(A1,ROUND(B1,2)', context('C1', { A1: 1, B1: 1 }))
    expect(p.message).toMatch(/closing parenthesis is missing/)
    expect(p.start).toBe(4)
    expect(p.fix?.text).toBe('=SUM(A1,ROUND(B1,2))')
  })
  it('reports an extra closing parenthesis and an open quote', () => {
    expect(only('unclosed', '=SUM(A1))', context('C1', { A1: 1 }))[0].fix?.text).toBe('=SUM(A1)')
    expect(only('unclosed', '="abc', context('C1', {}))[0].message).toMatch(/closing quote/)
    expect(only('unclosed', '="a""b"', context('C1', {}))).toEqual([])
    expect(only('unclosed', '="a""', context('C1', {}))).toHaveLength(1)
  })
  it('reports unknown functions with a suggestion', () => {
    const [p] = only('unknown-function', '=SUMM(A1:A3)', context('C1', {}))
    expect(p.message).toMatch(/no function called SUMM.*SUM\?/)
    expect(p.fix?.text).toBe('=SUM(A1:A3)')
    expect('=SUMM(A1:A3)'.slice(p.start, p.end)).toBe('SUMM')
  })
  it('knows LET/LAMBDA names, named LAMBDAs, custom and plugin functions', () => {
    const ctx = context('C1', { A1: 1 })
    expect(only('unknown-function', '=LET(f,LAMBDA(x,x*2),f(A1))', ctx)).toEqual([])
    expect(only('unknown-function', '=LAMBDA(x,x+1)(A1)', ctx)).toEqual([])
    expect(only('unknown-function', '=MAP(A1:A3,LAMBDA(v,v*2))', ctx)).toEqual([])
    expect(only('unknown-function', '=DoubleIt(A1)', ctx)).toEqual([])
    expect(only('unknown-function', '=myfn(A1)+texts.upper("a")', ctx)).toEqual([])
    expect(only('unknown-function', '=_xlfn.SEQUENCE(3)', ctx)).toEqual([])
    expect(only('unknown-function', '=SUM(A1)', { ...ctx, functions: new Set() })).toEqual([])
  })
  it('reports #REF!', () => {
    expect(rules(lintFormula('=SUM(#REF!)+Sheet2!#REF!', context('C1', {})))).toContain('ref-error')
  })
})

describe('structured references, dot syntax, arrays', () => {
  it('gives no problems for structured references', () => {
    const ctx = context('D3', { D2: '=[@Qty]*[@Price]', D4: '=[@Qty]*[@Price]' })
    expect(lintFormula('=[@Qty]*[@Price]', ctx)).toEqual([])
    expect(lintFormula('=SUM(Table1[Sales])', ctx)).toEqual([])
    expect(lintFormula('=Table1[[#Totals],[Sales]]', ctx)).toEqual([])
    expect(lintFormula('=SUM(table1[@[Qty]:[Price]])', ctx)).toEqual([])
  })
  it('treats dot syntax as a reference with a field', () => {
    const ctx = context('C3', { A3: 'Microsoft', C2: '=A2.Price', C4: '=A4.Price' })
    expect(lintFormula('=A3.Price', ctx)).toEqual([])
    expect(lintFormula('=A3.[52 week high]', ctx)).toEqual([])
    expect(lintFormula("='My Sheet'!A2.Capital", ctx)).toEqual([])
    expect(lintFormula('=A2:A5.Price', ctx)).toEqual([])
    expect(lintFormula('=FIELDVALUE(A3,"Price")', ctx)).toEqual([])
  })
  it('accepts array formulas and constants', () => {
    const ctx = context('D1', { A1: 1, A2: 2, B1: 1, B2: 2 })
    expect(lintFormula('=SUM(A1:A2*B1:B2)', ctx)).toEqual([])
    expect(lintFormula('=SUM({1,2;3,4})', ctx)).toEqual([])
    expect(lintFormula('=SEQUENCE(3)*{1,2}', ctx)).toEqual([])
    expect(rules(lintFormula('=SUM({1,2', ctx))).toContain('unclosed')
  })
  it('accepts absolute references and whole columns', () => {
    const ctx = context('D1', { A1: 1, B1: 2 })
    expect(lintFormula('=$A$1+B$1', ctx)).toEqual([])
    expect(lintFormula('=SUM(A:A)', ctx)).toEqual([])
    expect(lintFormula('=SUM(1:1)', ctx)).toEqual([])
  })
  it('respects rule switches and plain text', () => {
    expect(lintFormula('=SUMM(1)', context('C1', {}), { 'unknown-function': false })).toEqual([])
    expect(lintFormula('hello', context('C1', {}))).toEqual([])
    expect(lintFormula('=', context('C1', {}))).toEqual([])
  })
})

describe('performance', () => {
  it('lints 1,000 formulas in under a second', () => {
    const grid: Grid = { ...columnTotals }
    for (let r = 2; r <= 40; r++) grid[`A${r}`] = r % 7 === 0 ? 'x' : r
    const formulas = [
      '=SUM(D2:D9)', '=VLOOKUP("fig",A2:B40,2)', '=IF(A3>2,ROUND(A3*0.2,2),SUMM(A3))', '=LET(x,A2,y,LAMBDA(v,v*2),y(x)+[@Qty])',
      '=SUM(A2:A40)', "='Q1 Data'!B2*$F$1", '=A2.Price+B2', '=MATCH(3,A2:A40)',
    ]
    const start = performance.now()
    for (let i = 0; i < 1000; i++) lintFormula(formulas[i % formulas.length], context('D11', grid))
    expect(performance.now() - start).toBeLessThan(1000)
  })
})

describe('typing at the end', () => {
  it('does not report a missing parenthesis or quote while the caret is at the end', () => {
    const ctx = { ...context('C1', { A1: 1 }), caret: 9 }
    expect(only('unclosed', '=SUM(A1,2', ctx)).toEqual([])
    expect(only('unclosed', '="abc', { ...ctx, caret: 5 })).toEqual([])
    expect(only('unclosed', '=SUM(A1,2', { ...ctx, caret: 4 })).toHaveLength(1)
    // An extra closing parenthesis is reported wherever the caret is.
    expect(only('unclosed', '=SUM(A1))', { ...ctx, caret: 9 })).toHaveLength(1)
  })
})
