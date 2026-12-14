import { describe, expect, it } from 'vitest'
import { applySuggestion, type Catalog, formatPattern, formatValue, highlight, parseFormat, suggest } from '../../src/data/model/dax/editor'
import { renameTableInDax } from '../../src/data/model/dax/rename'

const CATALOG: Catalog = {
  tables: [
    { name: 'Sales', columns: ['Amount', 'Units', 'OrderDate'] },
    { name: 'Region', columns: ['Name'] },
    { name: 'Date', columns: ['Date', 'Year'] },
    { name: 'Sales Targets', columns: ['Target'] },
  ],
  measures: ['Total Sales', 'Sales LY'],
  home: 'Sales',
}

describe('highlighting', () => {
  it('kinds of each run, covering the text', () => {
    const text = "CALCULATE([Total Sales], 'Date'[Year] = 2024, Region[Name] = \"West\") // note"
    const runs = highlight(text, CATALOG)
    expect(runs.map((run) => run.text).join('')).toBe(text)
    const kind = (piece: string) => runs.find((run) => run.text === piece)?.kind
    expect(kind('CALCULATE')).toBe('fn')
    expect(kind('[Total Sales]')).toBe('measure')
    expect(kind("'Date'")).toBe('table')
    expect(kind('[Year]')).toBe('column')
    expect(kind('Region')).toBe('table')
    expect(kind('2024')).toBe('num')
    expect(kind('"West"')).toBe('str')
    expect(kind('// note')).toBe('comment')
  })

  it('half-typed text never throws: the rest is one error run', () => {
    const runs = highlight('SUM(Sales[Amou', CATALOG)
    expect(runs.map((run) => run.text).join('')).toBe('SUM(Sales[Amou')
    expect(runs.at(-1)).toMatchObject({ kind: 'error', text: '[Amou' })
    expect(highlight('1 # 2').map((run) => run.kind)).toEqual(['num', 'space', 'error'])
  })
})

describe('suggestions', () => {
  const at = (text: string) => suggest(text, text.length, CATALOG)

  it('functions and tables for a word', () => {
    const s = at('CALC')
    expect(s?.items[0]).toMatchObject({ label: 'CALCULATE', insert: 'CALCULATE(', kind: 'function' })
    expect(at('Reg')?.items.map((item) => item.label)).toEqual(['Region', 'Region[Name]'])
  })

  it('columns after Table[ and quoted tables', () => {
    expect(at('SUM(Sales[A')?.items.map((item) => item.insert)).toEqual(['[Amount]', '[OrderDate]'])
    expect(at("SUM('Date'[")?.items.map((item) => item.label)).toEqual(['Date', 'Year'])
    expect(at("COUNTROWS('Sal")?.items.map((item) => item.insert)).toEqual(["'Sales'", "'Sales Targets'"])
  })

  it('measures (and the home table columns) after a bare [', () => {
    expect(at('DIVIDE([Tot')?.items.map((item) => item.label)).toEqual(['Total Sales'])
    expect(at('[')?.items.map((item) => `${item.kind}:${item.label}`)).toEqual(['measure:Total Sales', 'measure:Sales LY', 'column:Amount', 'column:Units', 'column:OrderDate'])
  })

  it('nothing inside text', () => {
    expect(at('IF(1, "CALC')).toBeNull()
  })

  it('accepting replaces the typed part, including what follows the caret', () => {
    const text = 'SUM(Sales[Am]) + 1'
    const s = suggest(text, 12, CATALOG)!
    expect(applySuggestion(text, s, s.items[0])).toEqual({ text: 'SUM(Sales[Amount]) + 1', caret: 17 })
    const word = 'CALCU'
    const w = suggest(word, 5, CATALOG)!
    expect(applySuggestion(word, w, w.items[0])).toEqual({ text: 'CALCULATE(', caret: 10 })
  })
})

describe('formats', () => {
  it('patterns and back', () => {
    expect(formatPattern('number', 2)).toBe('#,##0.00')
    expect(formatPattern('percent', 1)).toBe('0.0%')
    expect(formatPattern('currency', 0)).toBe('$#,##0')
    expect(formatPattern('general', 3)).toBe('')
    expect(parseFormat('0.0%')).toEqual({ kind: 'percent', decimals: 1 })
    expect(parseFormat('$#,##0.00')).toEqual({ kind: 'currency', decimals: 2 })
    expect(parseFormat(undefined).kind).toBe('general')
  })

  it('preview values', () => {
    expect(formatValue(1234.567, '#,##0.00')).toBe('1,234.57')
    expect(formatValue(0.1234, '0.0%')).toBe('12.3%')
    expect(formatValue(-5, '$#,##0.00')).toBe('-$5.00')
    expect(formatValue(null, '0%')).toBe('(blank)')
    expect(formatValue(0.1 + 0.2, undefined)).toBe('0.3')
  })
})

describe('renaming a table in DAX text', () => {
  it('table references only, quoted when needed', () => {
    expect(renameTableInDax("SUM(Sales[Amount]) + COUNTROWS(Sales) + SUM('Sales'[Units])", 'Sales', 'Orders')).toBe('SUM(Orders[Amount]) + COUNTROWS(Orders) + SUM(Orders[Units])')
    expect(renameTableInDax('SUM(Sales[Amount])', 'sales', 'Sales Data')).toBe("SUM('Sales Data'[Amount])")
    expect(renameTableInDax('"Sales" & [Sales]', 'Sales', 'Orders')).toBe('"Sales" & [Sales]')
    expect(renameTableInDax("DATEADD('Date'[Date], -1, MONTH)", 'Month', 'M')).toBe("DATEADD('Date'[Date], -1, MONTH)")
    expect(renameTableInDax('SUM(Sales[', 'Sales', 'X')).toBe('SUM(Sales[')
  })
})
