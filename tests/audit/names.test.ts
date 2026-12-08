import { describe, expect, it } from 'vitest'
import { absoluteRef, applyNames, guessLabelEdges, nameFromLabel, namesFromSelection, rangeOfRefersTo, validateName, WORKBOOK_SCOPE } from '../../src/audit/names/logic'
import { parseCell, parseRange } from '../../src/io/a1'

describe('name validation (Excel rules)', () => {
  it('accepts ordinary names', () => {
    for (const name of ['Sales', 'tax_rate', '_hidden', '\\weird', 'Total.2024', 'Q1Sales', 'Übersicht', 'a', 'ABCD1', 'A1048577', 'XFE1', 'Rate?']) expect(validateName(name), name).toBeNull()
  })
  it('rejects empty names, spaces and bad characters', () => {
    expect(validateName('')).toMatch(/Enter a name/)
    expect(validateName('tax rate')).toMatch(/spaces/)
    expect(validateName('2024Sales')).toMatch(/begin with/)
    expect(validateName('.dot')).toMatch(/begin with/)
    expect(validateName('a-b')).toMatch(/only letters/)
    expect(validateName('a+b')).toMatch(/only letters/)
    expect(validateName("it's")).toMatch(/only letters/)
  })
  it('rejects anything that reads as a cell reference', () => {
    for (const name of ['A1', 'a1', 'Z100', 'XFD1048576', 'AB12', 'R1C1', 'r2c3', 'R', 'C', 'r', 'c', 'RC', 'R5', 'C10', 'R[1]C[-1]']) expect(validateName(name), name).not.toBeNull()
  })
  it('rejects TRUE, FALSE and function names', () => {
    expect(validateName('true')).toMatch(/TRUE and FALSE/)
    expect(validateName('SUM', [], WORKBOOK_SCOPE, { isFunction: (name) => name.toUpperCase() === 'SUM' })).toMatch(/function/)
  })
  it('enforces the 255-character limit', () => {
    expect(validateName('a'.repeat(255))).toBeNull()
    expect(validateName('a'.repeat(256))).toMatch(/255/)
  })
  it('requires uniqueness within a scope, ignoring case', () => {
    const existing = [{ id: '1', name: 'Sales', scope: WORKBOOK_SCOPE }, { id: '2', name: 'Local', scope: 'sheet-1' }]
    expect(validateName('SALES', existing)).toMatch(/already exists in this workbook/)
    expect(validateName('local', existing, 'sheet-1')).toMatch(/already exists on this sheet/)
    // The same name may exist once per sheet and once for the workbook.
    expect(validateName('Sales', existing, 'sheet-1')).toBeNull()
    expect(validateName('Local', existing, 'sheet-2')).toBeNull()
    // Editing a name does not collide with itself.
    expect(validateName('sales', existing, WORKBOOK_SCOPE, { selfId: '1' })).toBeNull()
  })
})

describe('Create from Selection', () => {
  const grid: Record<string, unknown> = {
    A1: '', B1: 'Jan', C1: 'Feb', D1: 'Q1 Total',
    A2: 'North', B2: 10, C2: 20, D2: 30,
    A3: 'South East', B3: 11, C3: 21, D3: 32,
    A4: '2024 plan', B4: 12, C4: 22, D4: 34,
  }
  const read = (row: number, column: number) => {
    for (const [address, value] of Object.entries(grid)) {
      const cell = parseCell(address)!
      if (cell.row === row && cell.column === column) return value
    }
    return null
  }
  const selection = parseRange('A1:D4')!
  const text = (items: Array<{ name: string; range: ReturnType<typeof parseRange> }>) => items.map(({ name, range }) => `${name}=${absoluteRef('S', range!)}`)

  it('names columns after the top row', () => {
    expect(text(namesFromSelection(read, selection, { top: true }))).toEqual(['Jan=S!$B$2:$B$4', 'Feb=S!$C$2:$C$4', 'Q1_Total=S!$D$2:$D$4'])
  })
  it('names rows after the left column, making labels valid', () => {
    expect(text(namesFromSelection(read, parseRange('A2:D4')!, { left: true }))).toEqual(['North=S!$B$2:$D$2', 'South_East=S!$B$3:$D$3', '_2024_plan=S!$B$4:$D$4'])
  })
  it('with both, neither label row nor label column is part of a range', () => {
    expect(text(namesFromSelection(read, selection, { top: true, left: true }))).toEqual([
      'Jan=S!$B$2:$B$4', 'Feb=S!$C$2:$C$4', 'Q1_Total=S!$D$2:$D$4', 'North=S!$B$2:$D$2', 'South_East=S!$B$3:$D$3', '_2024_plan=S!$B$4:$D$4',
    ])
  })
  it('uses the bottom row and right column', () => {
    expect(text(namesFromSelection(read, parseRange('B1:C2')!, { bottom: true }))).toEqual(['_10=S!$B$1', '_20=S!$C$1'])
    expect(text(namesFromSelection(read, parseRange('A2:B3')!, { right: true }))).toEqual(['_10=S!$A$2', '_11=S!$A$3'])
  })
  it('skips blank labels and repeats', () => {
    const repeated = (row: number, column: number) => (row === 0 ? ['x', '', 'X'][column] : 1)
    expect(namesFromSelection(repeated, { startRow: 0, endRow: 2, startColumn: 0, endColumn: 2 }, { top: true }).map((item) => item.name)).toEqual(['x'])
  })
  it('guesses where the labels are', () => {
    expect(guessLabelEdges(read, selection)).toEqual({ top: true, left: true })
    expect(guessLabelEdges(read, parseRange('B2:D4')!)).toEqual({ top: false, left: false })
    expect(guessLabelEdges(read, parseRange('A2:D2')!)).toEqual({ top: false, left: true })
  })
  it('makes labels into names', () => {
    expect(nameFromLabel('Gross Margin %')).toBe('Gross_Margin__')
    expect(nameFromLabel('Q1')).toBe('Q1_')
    expect(nameFromLabel('  ')).toBeNull()
    expect(nameFromLabel('---')).toBeNull()
  })
})

describe('Apply Names', () => {
  const names = [
    { name: 'TaxRate', sheet: 'Sheet1', range: parseRange('B1')! },
    { name: 'Sales', sheet: 'Sheet1', range: parseRange('A2:A9')! },
    { name: 'Costs', sheet: 'Inputs', range: parseRange('C2:C9')! },
  ]
  it('replaces matching references, whatever their $ signs', () => {
    expect(applyNames('=SUM(A2:A9)*$B$1', names, 'Sheet1')).toEqual({ formula: '=SUM(Sales)*TaxRate', replaced: 2 })
    expect(applyNames('=SUM($A$2:$A$9)*B1', names, 'Sheet1').formula).toBe('=SUM(Sales)*TaxRate')
  })
  it('honours the sheet a reference is on', () => {
    expect(applyNames('=SUM(Inputs!C2:C9)-SUM(C2:C9)', names, 'Sheet1').formula).toBe('=SUM(Costs)-SUM(C2:C9)')
    expect(applyNames('=B1+Sheet1!B1', names, 'Inputs').formula).toBe('=B1+TaxRate')
  })
  it('leaves partial matches, text and everything else alone', () => {
    expect(applyNames('=SUM(A2:A8)+B2&"B1"', names, 'Sheet1')).toEqual({ formula: '=SUM(A2:A8)+B2&"B1"', replaced: 0 })
    expect(applyNames('=B1:INDEX(A:A,3)', names, 'Sheet1').replaced).toBe(0)
    expect(applyNames('= SUM( A2:A9 ) ', names, 'Sheet1').formula).toBe('= SUM( Sales ) ')
  })
  it('reads the range a name refers to', () => {
    expect(rangeOfRefersTo("='My Sheet'!$A$1:$B$2")).toEqual({ sheet: 'My Sheet', range: parseRange('A1:B2') })
    expect(rangeOfRefersTo('Sheet1!$B$1')).toEqual({ sheet: 'Sheet1', range: parseRange('B1') })
    expect(rangeOfRefersTo('=LAMBDA(x,x*2)')).toBeNull()
    expect(rangeOfRefersTo('=0.2')).toBeNull()
    expect(rangeOfRefersTo('=A1+B1')).toBeNull()
  })
})
