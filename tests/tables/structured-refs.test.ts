import { describe, expect, it } from 'vitest'
import {
  completionAt,
  completionsFor,
  findStructuredReferences,
  formatSpecifier,
  parseSpecifier,
  removeReferencesInFormula,
  renameColumnInFormula,
  renameTableInFormula,
  rewriteStructuredReferences,
  rewriteStructuredReferencesDetailed,
  type StructuredRefContext,
  type TableInfo,
  toDisplayForm,
  toFileForm,
} from '../../src/tables/structured-refs'

// Table1 on Data: header row 1, data rows 2-5, totals row 6, columns A:D.
const table1: TableInfo = {
  name: 'Table1',
  sheetName: 'Data',
  range: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 3 },
  columns: ['Region', 'Sales', 'Cost', 'Unit Price'],
  hasHeader: true,
  totalsRowCount: 1,
}
// Odd on "My Sheet": columns F:G, rows 10-12 (header 10), names that need escaping.
const odd: TableInfo = {
  name: 'Odd',
  sheetName: 'My Sheet',
  range: { startRow: 9, endRow: 11, startColumn: 5, endColumn: 6 },
  columns: ["It's #1 [x]", 'Total'],
  hasHeader: true,
  totalsRowCount: 0,
}
const tables = [table1, odd]
const at = (sheetName: string, row: number, column: number): StructuredRefContext => ({ tables, current: { sheetName, row, column } })
const onData = at('Data', 20, 10)
const rw = (formula: string, ctx: StructuredRefContext = onData) => rewriteStructuredReferences(formula, ctx)

describe('parsing specifiers', () => {
  it('reads every form', () => {
    expect(parseSpecifier('')).toEqual({ specials: [], thisRow: false, columns: null })
    expect(parseSpecifier('Sales')).toEqual({ specials: [], thisRow: false, columns: ['Sales'] })
    expect(parseSpecifier('[Sales]:[Cost]')).toEqual({ specials: [], thisRow: false, columns: ['Sales', 'Cost'] })
    expect(parseSpecifier('#All')).toEqual({ specials: ['all'], thisRow: false, columns: null })
    expect(parseSpecifier('#this  row')).toEqual({ specials: [], thisRow: true, columns: null })
    expect(parseSpecifier('[#Headers],[#Data],[Sales]')).toEqual({ specials: ['headers', 'data'], thisRow: false, columns: ['Sales'] })
    expect(parseSpecifier(' [#Totals] , [Sales] ')).toEqual({ specials: ['totals'], thisRow: false, columns: ['Sales'] })
    expect(parseSpecifier('[#This Row],[Sales]:[Cost]')).toEqual({ specials: [], thisRow: true, columns: ['Sales', 'Cost'] })
    expect(parseSpecifier('@')).toEqual({ specials: [], thisRow: true, columns: null })
    expect(parseSpecifier('@Sales')).toEqual({ specials: [], thisRow: true, columns: ['Sales'] })
    expect(parseSpecifier('@[Unit Price]')).toEqual({ specials: [], thisRow: true, columns: ['Unit Price'] })
    expect(parseSpecifier("[It''s '#1 '[x']]")).toEqual({ specials: [], thisRow: false, columns: ["It's #1 [x]"] })
  })

  it('rejects what Excel rejects', () => {
    expect(parseSpecifier('#Nope')).toBeNull()
    expect(parseSpecifier('[#This Row],[#Data]')).toBeNull()
    expect(parseSpecifier('[Sales],[Cost]')).toBeNull()
    expect(parseSpecifier('[Sales]:[Cost]:[Region]')).toBeNull()
    expect(parseSpecifier('[Sales')).toBeNull()
  })

  it('writes specifiers back as Excel shows them', () => {
    expect(formatSpecifier({ specials: [], thisRow: true, columns: ['Sales'] })).toBe('@Sales')
    expect(formatSpecifier({ specials: [], thisRow: true, columns: ['Unit Price'] })).toBe('@[Unit Price]')
    expect(formatSpecifier({ specials: [], thisRow: true, columns: null })).toBe('@')
    expect(formatSpecifier({ specials: [], thisRow: true, columns: ['Sales'] }, true)).toBe('[#This Row],[Sales]')
    expect(formatSpecifier({ specials: ['totals'], thisRow: false, columns: ['Sales'] })).toBe('[#Totals],[Sales]')
    expect(formatSpecifier({ specials: [], thisRow: false, columns: ['A', 'B'] })).toBe('[A]:[B]')
    expect(formatSpecifier({ specials: [], thisRow: false, columns: ["It's #1"] })).toBe("[It''s '#1]")
  })
})

describe('finding references', () => {
  it('skips strings, functions and other workbooks', () => {
    const found = findStructuredReferences('=SUM(Table1[Sales])&"Table1[Cost]"&[Book2.xlsx]Sheet1!A1+[Book2.xlsx]!Total+[@Cost]')
    expect(found.filter((ref) => ref.body !== null).map((ref) => [ref.table, ref.body])).toEqual([['Table1', 'Sales'], ['', '@Cost']])
  })
})

describe('rewriting to A1', () => {
  it('columns, ranges, the whole table', () => {
    expect(rw('=SUM(Table1[Sales])')).toBe('=SUM($B$2:$B$5)')
    expect(rw('=SUM(Table1[[Sales]:[Cost]])')).toBe('=SUM($B$2:$C$5)')
    expect(rw('=SUM(Table1[[Cost]:[Sales]])')).toBe('=SUM($B$2:$C$5)')
    expect(rw('=ROWS(Table1)')).toBe('=ROWS($A$2:$D$5)')
    expect(rw('=ROWS(Table1[])')).toBe('=ROWS($A$2:$D$5)')
    expect(rw('=SUM(Table1[[Unit Price]])+SUM(Table1[Unit Price])')).toBe('=SUM($D$2:$D$5)+SUM($D$2:$D$5)')
  })

  it('specials and their combinations', () => {
    expect(rw('=Table1[#All]')).toBe('=$A$1:$D$6')
    expect(rw('=Table1[#Data]')).toBe('=$A$2:$D$5')
    expect(rw('=Table1[#Headers]')).toBe('=$A$1:$D$1')
    expect(rw('=Table1[#Totals]')).toBe('=$A$6:$D$6')
    expect(rw('=Table1[[#Totals],[Sales]]')).toBe('=$B$6')
    expect(rw('=Table1[[#Headers],[Sales]]')).toBe('=$B$1')
    expect(rw('=Table1[[#Headers],[#Data],[Sales]]')).toBe('=$B$1:$B$5')
    expect(rw('=Table1[[#Data],[#Totals],[Sales]]')).toBe('=$B$2:$B$6')
    expect(rw('=Table1[[#All],[Sales]:[Cost]]')).toBe('=$B$1:$C$6')
    expect(rw('=Table1[[#Headers],[#Totals]]')).toBe('=#REF!')
    // No totals row: #Totals is #REF!.
    expect(rw("=Odd[#Totals]")).toBe('=#REF!')
  })

  it('this row and @', () => {
    const row3 = at('Data', 2, 7)
    expect(rw('=Table1[@Sales]', row3)).toBe('=$B$3')
    expect(rw('=Table1[[#This Row],[Sales]]', row3)).toBe('=$B$3')
    expect(rw('=Table1[@[Unit Price]]*2', row3)).toBe('=$D$3*2')
    expect(rw('=SUM(Table1[@[Sales]:[Cost]])', row3)).toBe('=SUM($B$3:$C$3)')
    expect(rw('=Table1[@]', row3)).toBe('=$A$3:$D$3')
    expect(rw('=Table1[#This Row]', row3)).toBe('=$A$3:$D$3')
    // Header, totals and rows outside the table: #VALUE! like Excel.
    expect(rw('=Table1[@Sales]', at('Data', 0, 7))).toBe('=#VALUE!')
    expect(rw('=Table1[@Sales]', at('Data', 5, 7))).toBe('=#VALUE!')
    expect(rw('=Table1[@Sales]', at('Data', 30, 7))).toBe('=#VALUE!')
    // Another sheet, same row: that row of the table, with the sheet named.
    expect(rw('=Table1[@Sales]', at('Other', 3, 0))).toBe('=Data!$B$4')
  })

  it('references without a table name inside a table', () => {
    const inTable = at('Data', 2, 3)
    expect(rw('=[@Sales]*[@Cost]', inTable)).toBe('=$B$3*$C$3')
    expect(rw('=[@[Unit Price]]', inTable)).toBe('=$D$3')
    expect(rw('=SUM([Sales])', inTable)).toBe('=SUM($B$2:$B$5)')
    // A totals-row formula: SUBTOTAL(109,[Sales]).
    expect(rw('=SUBTOTAL(109,[Sales])', at('Data', 5, 1))).toBe('=SUBTOTAL(109,$B$2:$B$5)')
    // Outside every table there is no table to mean.
    expect(rw('=[@Sales]', at('Data', 20, 20))).toBe('=#REF!')
    expect(rewriteStructuredReferencesDetailed('=[@Sales]', inTable).positional).toBe(true)
    expect(rewriteStructuredReferencesDetailed('=SUM(Table1[Sales])', inTable).positional).toBe(false)
  })

  it('escapes, odd names, case and cross-sheet quoting', () => {
    expect(rw("=Odd[[It''s '#1 '[x']]]")).toBe("='My Sheet'!$F$11:$F$12")
    expect(rw('=SUM(odd[total])')).toBe("=SUM('My Sheet'!$G$11:$G$12)")
    expect(rw('=SUM(TABLE1[SALES])')).toBe('=SUM($B$2:$B$5)')
    expect(rw("=Odd[@Total]", at('My Sheet', 10, 6))).toBe('=$G$11')
  })

  it('unknown tables and columns are #REF!; other names are left alone', () => {
    expect(rw('=SUM(Nope[Sales])')).toBe('=SUM(#REF!)')
    expect(rw('=SUM(Table1[Nope])')).toBe('=SUM(#REF!)')
    expect(rw('=SUM(MyName)+TRUE')).toBe('=SUM(MyName)+TRUE')
    expect(rw('="[Sales]"')).toBe('="[Sales]"')
  })

  it('this row with no cell to go by picks the row when evaluated', () => {
    expect(rw('=Table1[@Sales]', { tables })).toBe('=IF(OR(ROW()<2,ROW()>5),#VALUE!,INDEX(Data!$B$2:$B$5,ROW()-1))')
    expect(rw('=[@Total]', { tables })).toBe("=IF(OR(ROW()<11,ROW()>12),#VALUE!,INDEX('My Sheet'!$G$11:$G$12,ROW()-10))")
  })
})

describe('renames', () => {
  it('a table', () => {
    expect(renameTableInFormula('=SUM(table1[Sales])+Table1[@Cost]+ROWS(Table1)+"Table1[x]"+Table10[a]', 'Table1', 'Sales')).toBe('=SUM(Sales[Sales])+Sales[@Cost]+ROWS(Sales)+"Table1[x]"+Table10[a]')
  })

  it('a column, including references without a table name in the table', () => {
    const inTable = at('Data', 2, 3)
    expect(renameColumnInFormula('=[@Sales]*Table1[[#Totals],[sales]]+SUM(Table1[[Region]:[Sales]])+Odd[Total]', inTable, 'Table1', 'Sales', 'Net Sales'))
      .toBe('=[@[Net Sales]]*Table1[[#Totals],[Net Sales]]+SUM(Table1[[Region]:[Net Sales]])+Odd[Total]')
    // Outside the table, [@Sales] is not Table1's.
    expect(renameColumnInFormula('=[@Sales]', at('Data', 20, 20), 'Table1', 'Sales', 'X')).toBe('=[@Sales]')
    expect(renameColumnInFormula('=Table1[Sales]', onData, 'Table1', 'Sales', "It's")).toBe("=Table1[[It''s]]")
  })

  it('removed tables and columns become #REF!', () => {
    expect(removeReferencesInFormula('=SUM(Table1[Sales])+Odd[Total]+ROWS(Table1)', onData, 'Table1')).toBe('=SUM(#REF!)+Odd[Total]+ROWS(#REF!)')
    expect(removeReferencesInFormula('=SUM(Table1[Sales])+Table1[Cost]', onData, 'Table1', 'Sales')).toBe('=SUM(#REF!)+Table1[Cost]')
  })
})

describe('file and display forms', () => {
  it('writes [#This Row] and table names for files', () => {
    const inTable = at('Data', 2, 3)
    expect(toFileForm('=[@Sales]*[@[Unit Price]]+SUM([Cost])+Table1[@]', inTable)).toBe('=Table1[[#This Row],[Sales]]*Table1[[#This Row],[Unit Price]]+SUM(Table1[Cost])+Table1[#This Row]')
    expect(toFileForm('=Table1[[#Totals],[Sales]]', onData)).toBe('=Table1[[#Totals],[Sales]]')
  })

  it('shows @ and drops the own table name', () => {
    expect(toDisplayForm('=Table1[[#This Row],[Sales]]*Table1[[#This Row],[Unit Price]]+Odd[#This Row]')).toBe('=Table1[@Sales]*Table1[@[Unit Price]]+Odd[@]')
    expect(toDisplayForm('=Table1[[#This Row],[Sales]]+Table1[Cost]', at('Data', 2, 3))).toBe('=[@Sales]+Table1[Cost]')
  })
})

describe('formula entry help', () => {
  it('finds the reference being typed', () => {
    expect(completionAt('=SUM(Table1[', 12)).toEqual({ from: 12, table: 'Table1', query: '', inner: false, at: false })
    expect(completionAt('=SUM(Table1[Sa', 14)).toMatchObject({ from: 12, table: 'Table1', query: 'Sa' })
    expect(completionAt('=[@', 3)).toMatchObject({ table: '', query: '', at: true })
    expect(completionAt('=Table1[[#Totals],[', 19)).toMatchObject({ table: 'Table1', inner: true, query: '' })
    expect(completionAt('=SUM(Table1[Sales])', 19)).toBeNull()
    expect(completionAt('="Table1[', 9)).toBeNull()
  })

  it('offers columns and specials', () => {
    const labels = completionsFor(table1, completionAt('=Table1[', 8)!).map((item) => item.label)
    expect(labels).toEqual(['Region', 'Sales', 'Cost', 'Unit Price', '#All', '#Data', '#Headers', '#Totals', '#This Row', '@ - This Row'])
    const at = completionsFor(table1, completionAt('=[@u', 4)!)
    expect(at.map((item) => [item.label, item.insert])).toEqual([['Unit Price', '[Unit Price]]']])
  })
})
