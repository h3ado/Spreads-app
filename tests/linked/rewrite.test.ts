import { afterEach, describe, expect, it } from 'vitest'
import { setTableLayout } from '../../src/tables/layout'
import { rewriteForEngine } from '../../src/functions/rewrite'
import { findDottedFields, fromExcelFieldValues, rewriteLinkedFields, toExcelFieldValues } from '../../src/linked/rewrite'
import { fieldReference, fieldValue, findField, readLinkedState } from '../../src/linked/model'

describe('dot syntax for linked data types', () => {
  it('rewrites references followed by a field', () => {
    expect(rewriteLinkedFields('=A2.Price')).toBe('=FIELDVALUE(A2,"Price")')
    expect(rewriteLinkedFields('=$A$2.Population*2')).toBe('=FIELDVALUE($A$2,"Population")*2')
    expect(rewriteLinkedFields('=A2.[52 week high]-A2.[52 week low]')).toBe('=FIELDVALUE(A2,"52 week high")-FIELDVALUE(A2,"52 week low")')
    expect(rewriteLinkedFields('=A2.[Change (%)]')).toBe('=FIELDVALUE(A2,"Change (%)")')
    expect(rewriteLinkedFields('=Sheet1!A2.Capital')).toBe('=FIELDVALUE(Sheet1!A2,"Capital")')
    expect(rewriteLinkedFields("='My Sheet'!B3.Price")).toBe("=FIELDVALUE('My Sheet'!B3,\"Price\")")
    expect(rewriteLinkedFields("='It''s'!B3.Price")).toBe("=FIELDVALUE('It''s'!B3,\"Price\")")
    expect(rewriteLinkedFields('=A2:A5.Price')).toBe('=FIELDVALUE(A2:A5,"Price")')
    expect(rewriteLinkedFields('=SUM(A2:A5.Population)')).toBe('=SUM(FIELDVALUE(A2:A5,"Population"))')
    expect(rewriteLinkedFields('=IF(B1>0,A2.Price,-A2.Price)')).toBe('=IF(B1>0,FIELDVALUE(A2,"Price"),-FIELDVALUE(A2,"Price"))')
    // A bracketed field with Excel's ' escape and a double quote.
    expect(rewriteLinkedFields("=A2.[a']b]")).toBe('=FIELDVALUE(A2,"a]b")')
    expect(rewriteLinkedFields('=A2.[say "hi"]')).toBe('=FIELDVALUE(A2,"say ""hi""")')
  })

  it('leaves decimals, dotted function names, sheet names, strings and other brackets alone', () => {
    for (const formula of [
      '=1.5+A2',
      '=A2*1.5',
      '=.5*A1',
      '=1E2.5',
      '=STDEV.S(A1:A3)',
      '=FORECAST.ETS(A1,B1:B5,C1:C5)',
      '=NORM.S.DIST(1,TRUE)',
      '=T.TEST(A1:A3,B1:B3,2,1)',
      '=Sheet.1!A2',
      "='A2.Price'!B1",
      '="A2.Price"',
      '=CONCAT("x",A2,".Price")',
      '=Table1[A2.Price]',
      '={1.5,2.5}',
      '=A2.Price(1)',
      '=A2.',
      '=XFE1.Price',
      '=ZZZ1.Price',
      '=A0.Price',
      '=E1.5',
    ]) expect(rewriteLinkedFields(formula), formula).toBe(formula)
  })

  it('is part of the engine rewrite chain, and text without fields is untouched', () => {
    expect(rewriteForEngine('=A2.Price*2')).toBe('=FIELDVALUE(A2,"Price")*2')
    expect(rewriteForEngine('=SUM(A1:A3)')).toBe('=SUM(A1:A3)')
    expect(findDottedFields('=A2.Price+B3.[Market cap]').map((f) => [f.ref, f.field])).toEqual([['A2', 'Price'], ['B3', 'Market cap']])
  })

  it('converts to and from Excel\'s stored form _FV', () => {
    expect(toExcelFieldValues('=A2.Price+Sheet2!B4.[52 week high]')).toBe('=_FV(A2,"Price")+_FV(Sheet2!B4,"52 week high")')
    expect(fromExcelFieldValues('_FV(A2,"Price")+_FV(Sheet2!B4,"52 week high")')).toBe('A2.Price+Sheet2!B4.[52 week high]')
    expect(fromExcelFieldValues('=_FV(A2:A5,"Population")')).toBe('=A2:A5.Population')
    expect(fromExcelFieldValues('=_FV(INDEX(A2:A5,2),"Price")')).toBe('=FIELDVALUE(INDEX(A2:A5,2),"Price")')
    expect(fromExcelFieldValues('="_FV(A2,1)"')).toBe('="_FV(A2,1)"')
    expect(fromExcelFieldValues('=SUM(A1)')).toBe('=SUM(A1)')
  })
})

describe('fields', () => {
  it('finds fields by name, alias, without case or spaces', () => {
    expect(findField('stock', 'price')?.name).toBe('Price')
    expect(findField('stock', '52weekhigh')?.name).toBe('52 week high')
    expect(findField('stock', 'Change %')?.name).toBe('Change (%)')
    expect(findField('stock', 'pe')?.name).toBe('P/E')
    expect(findField('geography', 'Capital')?.name).toBe('Capital/Major City')
    expect(findField('geography', 'capital/major city')?.name).toBe('Capital/Major City')
    expect(findField('geography', 'Price')).toBeNull()
    expect(fieldReference('Price')).toBe('Price')
    expect(fieldReference('52 week high')).toBe('[52 week high]')
    const entity = { type: 'geography' as const, id: 'FRA', display: 'France', fields: { 'Capital/Major City': 'Paris', GDP: null, Extra: 3 }, fetchedAt: 0 }
    expect(fieldValue(entity, 'capital')).toMatchObject({ ok: true, value: 'Paris' })
    expect(fieldValue(entity, 'GDP')).toMatchObject({ ok: true, value: null })
    expect(fieldValue(entity, 'extra')).toMatchObject({ ok: true, value: 3 })
    expect(fieldValue(entity, 'Nope')).toEqual({ ok: false })
  })

  it('reads saved state defensively', () => {
    const state = readLinkedState({
      version: 1,
      sheets: {
        s1: {
          '1_0': { type: 'geography', id: 'FRA', display: 'France', fields: { Population: 1, Bad: { x: 1 }, Inf: Infinity }, fetchedAt: 5, source: 'x' },
          'bad key': { type: 'geography', id: 'X', display: 'X', fields: {} },
          '2_0': { type: 'planet', id: 'X', display: 'X', fields: {} },
        },
        s2: 'nonsense',
      },
    })
    expect(state).toEqual({ version: 1, sheets: { s1: { '1_0': { type: 'geography', id: 'FRA', display: 'France', fields: { Population: 1 }, fetchedAt: 5, source: 'x' } } } })
  })
})

describe('dot syntax next to structured table references', () => {
  afterEach(() => setTableLayout({ tables: [], sheets: {} }))

  it('never takes one for the other', () => {
    setTableLayout({
      tables: [{ unitId: 'u', sheetId: 's1', id: 't1', name: 'Sales', sheetName: 'Sheet1', range: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 1 }, columns: ['Country', 'Price'], hasHeader: true, totalsRowCount: 0 }],
      sheets: { u: { s1: 'Sheet1' } },
    })
    const at = { unitId: 'u', sheetId: 's1', row: 1, column: 3 }
    // Table references are not dot syntax, even with dots or field-like names inside the brackets.
    for (const formula of ['=SUM(Sales[Price])', '=Sales[[#This Row],[Price]]', '=[@Price]*2', '=Sales[A2.Price]']) {
      expect(rewriteLinkedFields(formula), formula).toBe(formula)
      expect(rewriteForEngine(formula, at), formula).not.toContain('FIELDVALUE')
    }
    expect(rewriteForEngine('=SUM(Sales[Price])', at)).toBe('=SUM($B$2:$B$5)')
    // Dot syntax with brackets is not a table reference; both in one formula.
    expect(rewriteForEngine('=A2.[52 week high]+SUM(Sales[Price])', at)).toBe('=FIELDVALUE(A2,"52 week high")+SUM($B$2:$B$5)')
    expect(rewriteForEngine('=A2.Price*[@Price]', at)).toMatch(/^=FIELDVALUE\(A2,"Price"\)\*/)
    expect(rewriteForEngine('=A2.Price*[@Price]', at)).not.toContain('[')
  })
})
