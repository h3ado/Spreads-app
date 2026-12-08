import { describe, expect, it } from 'vitest'
import { type CellInfo, createChecker, hardCodedNumbers, hasTwoDigitYear, looksNumeric, RULE_ORDER, type RuleSheet } from '../../src/audit/errors/rules'
import { DEFAULT_RULES, type RuleId } from '../../src/audit/store'
import { parseCell } from '../../src/io/a1'

type Cells = Record<string, string | number | boolean | { text: string }>

/**
 * A sheet from a map of addresses. Text starting with `=` is a formula (its value is given after
 * `|`, e.g. `=A1/0|#DIV/0!`; a number by default); `{ text }` is a value stored as text.
 */
function sheetOf(cells: Cells, extra: Partial<RuleSheet> = {}, others: Record<string, Cells> = {}): RuleSheet {
  const build = (source: Cells) => {
    const grid = new Map<string, CellInfo>()
    for (const [address, raw] of Object.entries(source)) {
      const { row, column } = parseCell(address)!
      let info: CellInfo
      if (typeof raw === 'object') info = { value: raw.text, formula: null, text: true }
      else if (typeof raw === 'string' && raw.startsWith('=')) {
        const [formula, shown] = raw.split('|')
        const value = shown === undefined ? 1 : shown === '' ? null : Number.isNaN(Number(shown)) ? shown : Number(shown)
        info = { value, formula, text: typeof value === 'string' && !value.startsWith('#') }
      } else info = { value: raw, formula: null, text: typeof raw === 'string' }
      grid.set(`${row},${column}`, info)
    }
    return grid
  }
  const grid = build(cells)
  const otherGrids = Object.fromEntries(Object.entries(others).map(([name, source]) => [name, build(source)]))
  return {
    rowCount: 100,
    columnCount: 26,
    cell: (row, column) => grid.get(`${row},${column}`) ?? null,
    cellOn: (sheet, row, column) => (otherGrids[sheet] ? otherGrids[sheet].get(`${row},${column}`) ?? null : undefined),
    protection: null,
    tables: [],
    ...extra,
  }
}

const only = (rule: RuleId): Record<RuleId, boolean> => Object.fromEntries(RULE_ORDER.map((id) => [id, id === rule])) as Record<RuleId, boolean>

function flagged(sheet: RuleSheet, rule: RuleId, address: string): boolean {
  const { row, column } = parseCell(address)!
  return createChecker(sheet, only(rule)).check(row, column)?.rule === rule
}

describe('error value', () => {
  const sheet = sheetOf({ A1: '=1/0|#DIV/0!', A2: '=VLOOKUP(1,B:B,1,0)|#N/A', A3: '=1+1|2', A4: '#hashtag', A5: '#N/A' })
  it('flags cells whose value is an error, formula or not', () => {
    expect(flagged(sheet, 'errorValue', 'A1')).toBe(true)
    expect(flagged(sheet, 'errorValue', 'A2')).toBe(true)
    expect(flagged(sheet, 'errorValue', 'A5')).toBe(true)
  })
  it('leaves values and text that merely starts with # alone', () => {
    expect(flagged(sheet, 'errorValue', 'A3')).toBe(false)
    expect(flagged(sheet, 'errorValue', 'A4')).toBe(false)
  })
  it('explains the error', () => {
    expect(createChecker(sheet, DEFAULT_RULES).check(0, 0)).toMatchObject({ title: 'Divide by Zero Error', detail: expect.stringContaining('dividing by zero') })
  })
})

describe('inconsistent formula (Excel: differs from both neighbours, which agree with each other)', () => {
  it('flags the odd one out in a row of filled formulas', () => {
    const sheet = sheetOf({ B5: '=SUM(B1:B4)', C5: '=SUM(C1:C3)', D5: '=SUM(D1:D4)' })
    expect(flagged(sheet, 'inconsistentFormula', 'C5')).toBe(true)
    expect(flagged(sheet, 'inconsistentFormula', 'B5')).toBe(false)
    expect(flagged(sheet, 'inconsistentFormula', 'D5')).toBe(false)
  })
  it('flags the odd one out in a column', () => {
    const sheet = sheetOf({ C1: '=A1*B1', C2: '=A2+B2', C3: '=A3*B3' })
    expect(flagged(sheet, 'inconsistentFormula', 'C2')).toBe(true)
  })
  it('accepts a consistent fill, absolute references included', () => {
    const sheet = sheetOf({ C1: '=A1*$F$1', C2: '=A2*$F$1', C3: '=A3*$F$1' })
    for (const cell of ['C1', 'C2', 'C3']) expect(flagged(sheet, 'inconsistentFormula', cell)).toBe(false)
  })
  it('treats a hard-coded absolute reference among relative ones as inconsistent', () => {
    const sheet = sheetOf({ C1: '=A1*2', C2: '=$A$2*2', C3: '=A3*2' })
    expect(flagged(sheet, 'inconsistentFormula', 'C2')).toBe(true)
  })
  it('does not flag when the neighbours disagree with each other, or when one side is not a formula', () => {
    expect(flagged(sheetOf({ C1: '=A1*2', C2: '=A2+5', C3: '=A3/2' }), 'inconsistentFormula', 'C2')).toBe(false)
    expect(flagged(sheetOf({ C1: '=A1*2', C2: '=A2+5', C3: 7 }), 'inconsistentFormula', 'C2')).toBe(false)
    // A total at the end of a row has a neighbour on one side only.
    expect(flagged(sheetOf({ A1: '=X1*2', B1: '=Y1*2', C1: '=SUM(A1:B1)' }), 'inconsistentFormula', 'C1')).toBe(false)
  })
  it('ignores case and spacing', () => {
    const sheet = sheetOf({ C1: '=sum(A1:B1)', C2: '= SUM( A2:B2 )', C3: '=SUM(A3:B3)' })
    expect(flagged(sheet, 'inconsistentFormula', 'C2')).toBe(false)
  })
})

describe('formula omits adjacent cells', () => {
  it('flags SUM(A1:A9) when A10 holds a number', () => {
    const cells: Cells = { A12: '=SUM(A1:A9)' }
    for (let r = 1; r <= 10; r++) cells[`A${r}`] = r
    expect(flagged(sheetOf(cells), 'omittedCells', 'A12')).toBe(true)
  })
  it('flags a row range with a number just before it', () => {
    expect(flagged(sheetOf({ A1: 1, B1: 2, C1: 3, F1: '=SUM(B1:C1)' }), 'omittedCells', 'F1')).toBe(true)
  })
  it('does not flag a total directly under its range, a range next to text, or a cell used elsewhere in the formula', () => {
    expect(flagged(sheetOf({ A1: 1, A2: 2, A3: '=SUM(A1:A2)' }), 'omittedCells', 'A3')).toBe(false)
    expect(flagged(sheetOf({ A1: 'Header', A2: 1, A3: 2, A5: '=SUM(A2:A3)' }), 'omittedCells', 'A5')).toBe(false)
    expect(flagged(sheetOf({ A1: 1, A2: 2, A3: 3, A5: '=SUM(A1:A2)+A3' }), 'omittedCells', 'A5')).toBe(false)
  })
  it('does not apply to single cells or two-dimensional blocks', () => {
    expect(flagged(sheetOf({ A1: 1, A2: 2, B1: '=A1*2' }), 'omittedCells', 'B1')).toBe(false)
    expect(flagged(sheetOf({ A1: 1, B1: 2, A2: 3, B2: 4, A3: 5, D1: '=SUM(A1:B2)' }), 'omittedCells', 'D1')).toBe(false)
  })
})

describe('number stored as text', () => {
  const sheet = sheetOf({ A1: { text: '123' }, A2: { text: '1,234.50' }, A3: { text: '45%' }, A4: { text: 'abc' }, A5: 123, A6: { text: '12 apples' }, A7: { text: '-0.5' }, A8: { text: '' } })
  it('flags numeric text', () => {
    for (const cell of ['A1', 'A2', 'A3', 'A7']) expect(flagged(sheet, 'numberAsText', cell), cell).toBe(true)
  })
  it('leaves real numbers and ordinary text alone', () => {
    for (const cell of ['A4', 'A5', 'A6', 'A8']) expect(flagged(sheet, 'numberAsText', cell), cell).toBe(false)
  })
  it('recognises what reads as a number', () => {
    expect(looksNumeric('1e5')).toBe(true)
    expect(looksNumeric('$1,000')).toBe(true)
    expect(looksNumeric('.')).toBe(false)
    expect(looksNumeric('1-2')).toBe(false)
  })
})

describe('unlocked cells containing formulas', () => {
  const cells: Cells = { A1: '=B1*2', C3: '=B3*2', D4: 5 }
  it('never fires without protection data', () => {
    expect(flagged(sheetOf(cells), 'unlockedFormula', 'A1')).toBe(false)
  })
  it('flags formulas outside the protected ranges', () => {
    const sheet = sheetOf(cells, { protection: { whole: false, ranges: [{ startRow: 2, endRow: 5, startColumn: 2, endColumn: 2 }] } })
    expect(flagged(sheet, 'unlockedFormula', 'A1')).toBe(true)
    expect(flagged(sheet, 'unlockedFormula', 'C3')).toBe(false)
    expect(flagged(sheet, 'unlockedFormula', 'D4')).toBe(false)
  })
  it('flags nothing when the whole sheet is protected', () => {
    expect(flagged(sheetOf(cells, { protection: { whole: true, ranges: [] } }), 'unlockedFormula', 'A1')).toBe(false)
  })
})

describe('formulas referring to empty cells', () => {
  const sheet = sheetOf({ A1: 5, B1: '=A1+A2', B2: '=A1*2', B3: '=SUM(C1:C3)', B4: '=SUM(A1:A3)', B5: '=Other!A1', B6: '=Other!B9', B7: '=Missing!A1', B8: '=SUM(A:A)' }, {}, { Other: { A1: 1 } })
  it('flags a reference to an empty cell or an entirely empty range, on this or another sheet', () => {
    expect(flagged(sheet, 'emptyReference', 'B1')).toBe(true)
    expect(flagged(sheet, 'emptyReference', 'B3')).toBe(true)
    expect(flagged(sheet, 'emptyReference', 'B6')).toBe(true)
  })
  it('accepts references to filled cells, partly filled ranges, whole columns and sheets that do not exist', () => {
    for (const cell of ['B2', 'B4', 'B5', 'B7', 'B8']) expect(flagged(sheet, 'emptyReference', cell), cell).toBe(false)
  })
})

describe('text dates with two-digit years', () => {
  it('recognises the forms Excel does', () => {
    for (const text of ['3/14/98', '14-03-98', '14.3.98', '14-Mar-98', '14 March 98', 'Mar-98', "March 14, '98", 'Sept 3, 05']) expect(hasTwoDigitYear(text), text).toBe(true)
    for (const text of ['3/14/1998', '14-Mar-1998', 'March 98 units', '3/14', '98', 'Q3-98x']) expect(hasTwoDigitYear(text), text).toBe(false)
  })
  it('flags only text cells', () => {
    const sheet = sheetOf({ A1: { text: '1/2/99' }, A2: 36162, A3: '="1/2/99"|1/2/99', A4: { text: '1/2/1999' } })
    expect(flagged(sheet, 'twoDigitYear', 'A1')).toBe(true)
    for (const cell of ['A2', 'A3', 'A4']) expect(flagged(sheet, 'twoDigitYear', cell), cell).toBe(false)
  })
})

describe('inconsistent calculated column in a table', () => {
  const table = { startRow: 0, endRow: 5, startColumn: 0, endColumn: 2, header: true }
  const sheet = sheetOf({
    A1: 'Qty', B1: 'Price', C1: 'Total',
    A2: 1, B2: 2, C2: '=A2*B2',
    A3: 1, B3: 2, C3: '=A3*B3',
    A4: 1, B4: 2, C4: '=A4+B4',
    A5: 1, B5: 2, C5: 99,
    A6: 1, B6: 2, C6: '=A6*B6',
    E2: '=A2*B2', E3: '=A3+B3', E4: '=A4*B4',
  }, { tables: [table] })
  it('flags a different formula and a typed-over value in a calculated column', () => {
    expect(flagged(sheet, 'inconsistentColumn', 'C4')).toBe(true)
    expect(flagged(sheet, 'inconsistentColumn', 'C5')).toBe(true)
  })
  it('leaves the column formula, the header, plain data columns and cells outside the table alone', () => {
    for (const cell of ['C2', 'C3', 'C6', 'C1', 'A3', 'E3']) expect(flagged(sheet, 'inconsistentColumn', cell), cell).toBe(false)
  })
  it('needs a majority formula', () => {
    const mixed = sheetOf({ C1: 'T', C2: '=A2*B2', C3: '=A3+B3', C4: 5 }, { tables: [{ ...table, endRow: 3 }] })
    for (const cell of ['C2', 'C3', 'C4']) expect(flagged(mixed, 'inconsistentColumn', cell), cell).toBe(false)
  })
})

describe('model check: hard-coded numbers', () => {
  it('finds assumptions typed into formulas', () => {
    expect(hardCodedNumbers('=A1*1.2')).toEqual([1.2])
    expect(hardCodedNumbers('=A1*(1+0.05)^B1')).toEqual([0.05])
    expect(hardCodedNumbers('=IF(A1>5000,A1*0.3,0)')).toEqual([5000, 0.3])
    expect(hardCodedNumbers('=SUM(A1:A9)-250')).toEqual([250])
    expect(hardCodedNumbers('=A1*{0.1,0.2}')).toEqual([0.1, 0.2])
    expect(hardCodedNumbers('=-7*A1')).toEqual([-7])
  })
  it('accepts 0, 1, -1, 100, 12 and 365', () => {
    for (const formula of ['=A1*100', '=A1/12', '=A1/365', '=1-A1', '=A1*-1', '=IF(A1=0,1,A2)', '=A1+0']) expect(hardCodedNumbers(formula), formula).toEqual([])
  })
  it('accepts numbers in arguments that are conventionally literal', () => {
    for (const formula of [
      '=ROUND(A1,2)', '=ROUNDUP(A1*B1,-3)', '=INDEX(A1:C9,3,2)', '=VLOOKUP(A1,D:F,3,FALSE)', '=LEFT(A1,4)', '=MID(A1,2,5)', '=DATE(2024,12,31)',
      '=EOMONTH(A1,3)', '=LARGE(A1:A9,2)', '=OFFSET(A1,2,3)', '=MOD(A1,7)', '=SUBTOTAL(9,A1:A9)', '=SEQUENCE(5,2)', '=CHOOSE(2,A1,B1)', '=ROUND(A1,2+1)',
    ]) expect(hardCodedNumbers(formula), formula).toEqual([])
  })
  it('still flags the other arguments of those functions', () => {
    expect(hardCodedNumbers('=ROUND(A1*1.175,2)')).toEqual([1.175])
    expect(hardCodedNumbers('=VLOOKUP(42,D:F,3,FALSE)')).toEqual([42])
  })
  it('ignores digits in references, names, text and function names', () => {
    for (const formula of ['=A10+B20', '=LOG10(A1)', '="costs 500"&A1', '=Sheet2!C3', '=Rate2024*A1', '=SUM($A$5:$A$50)']) expect(hardCodedNumbers(formula), formula).toEqual([])
  })
  it('is off by default and reports the numbers when on', () => {
    const sheet = sheetOf({ A1: '=B1*1.2' })
    expect(createChecker(sheet, DEFAULT_RULES).check(0, 0)).toBeNull()
    expect(createChecker(sheet, { ...DEFAULT_RULES, hardCoded: true }).check(0, 0)).toMatchObject({ rule: 'hardCoded', detail: expect.stringContaining('1.2') })
  })
})

describe('the checker', () => {
  it('reports the first rule a cell breaks, and all of them on request', () => {
    const sheet = sheetOf({ C1: '=A1*2|1', C2: '=A2*3.5|#DIV/0!', C3: '=A3*2|1' })
    const checker = createChecker(sheet, { ...DEFAULT_RULES, hardCoded: true })
    expect(checker.check(1, 2)?.rule).toBe('errorValue')
    expect(checker.checkAll(1, 2).map((issue) => issue.rule)).toEqual(['errorValue', 'inconsistentFormula', 'hardCoded'])
  })
  it('returns nothing for empty cells and when every rule is off', () => {
    const sheet = sheetOf({ A1: '=1/0|#DIV/0!' })
    expect(createChecker(sheet, DEFAULT_RULES).check(5, 5)).toBeNull()
    const off = Object.fromEntries(RULE_ORDER.map((id) => [id, false])) as Record<RuleId, boolean>
    expect(createChecker(sheet, off).check(0, 0)).toBeNull()
  })
})
