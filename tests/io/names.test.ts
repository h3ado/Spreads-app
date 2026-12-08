import { describe, expect, it } from 'vitest'
import { isPlainReference, type UniverDefinedName } from '../../src/io/xlsx/names'
import { hasOpenpyxl, importFixture, openpyxl, readParts, roundTrip } from './helpers'

const byName = (names: Record<string, UniverDefinedName> | undefined) => Object.values(names ?? {})

describe('defined names', () => {
  it('tells plain references from formulas', () => {
    expect(isPlainReference('Model!$B$2:$B$7')).toBe(true)
    expect(isPlainReference("'Target Sheet'!$B$2")).toBe(true)
    expect(isPlainReference('Model!$A:$A')).toBe(true)
    expect(isPlainReference('SUM(Model!$B$2:$B$7)')).toBe(false)
    expect(isPlainReference('0.25')).toBe(false)
  })

  it('imports workbook and sheet names, formulas, LAMBDAs, hidden names and comments', async () => {
    const book = await importFixture('names.xlsx')
    const names = byName(book.resource('SHEET_DEFINED_NAME_PLUGIN'))
    const model = book.sheet('Model').id
    const inputs = book.sheet('Inputs').id
    const find = (name: string, scope = 'AllDefaultWorkbook') => names.find((item) => item.name === name && item.localSheetId === scope)
    expect(find('Revenue')).toMatchObject({ formulaOrRefString: 'Model!$B$2:$B$7' })
    expect(find('TaxRate')).toMatchObject({ formulaOrRefString: 'Model!$G$1', comment: 'Corporate tax' })
    expect(find('GrossMargin')).toMatchObject({ formulaOrRefString: '=SUM(Model!$D$2:$D$7)/SUM(Model!$B$2:$B$7)' })
    expect(find('Secret')).toMatchObject({ hidden: true })
    expect(find('AddTax')).toMatchObject({ formulaOrRefString: '=LAMBDA(x,x*(1+Model!$G$1))' })
    expect(find('Local', model)).toMatchObject({ formulaOrRefString: 'Model!$A$1' })
    expect(find('Local', inputs)).toMatchObject({ formulaOrRefString: 'Inputs!$A$1' })
    // Built-in print names are not Univer names.
    expect(names.some((item) => item.name.startsWith('_xlnm'))).toBe(false)
  })

  it('exports them back with prefixes and scopes, stable through a second import', async () => {
    const first = await importFixture('names.xlsx')
    const second = await roundTrip(first)
    const strip = (list: UniverDefinedName[]) => list.map(({ id: _id, ...rest }) => rest).sort((a, b) => `${a.name}${a.localSheetId}`.localeCompare(`${b.name}${b.localSheetId}`))
    expect(strip(byName(second.resource('SHEET_DEFINED_NAME_PLUGIN')))).toEqual(strip(byName(first.resource('SHEET_DEFINED_NAME_PLUGIN'))))
    const workbook = await (await readParts(second.bytes)).text('xl/workbook.xml')
    expect(workbook).toContain('<definedName name="AddTax">_xlfn.LAMBDA(_xlpm.x,_xlpm.x*(1+Model!$G$1))</definedName>')
    expect(workbook).toMatch(/<definedName name="Local" localSheetId="1">Inputs!\$A\$1<\/definedName>/)
    expect(workbook).toMatch(/<definedName name="Secret" hidden="1">/)
  })

  it.skipIf(!hasOpenpyxl)('is read back by openpyxl', async () => {
    const { bytes } = await roundTrip(await importFixture('names.xlsx'))
    const result = openpyxl<Record<string, string>>(bytes, [
      'wb = openpyxl.load_workbook(path)',
      'out = {n: d.attr_text for n, d in wb.defined_names.items()}',
      'out["Local@Inputs"] = wb["Inputs"].defined_names["Local"].attr_text',
      'print(json.dumps(out))',
    ].join('\n'))
    expect(result.Revenue).toBe('Model!$B$2:$B$7')
    expect(result.GrossMargin).toBe('SUM(Model!$D$2:$D$7)/SUM(Model!$B$2:$B$7)')
    expect(result['Local@Inputs']).toBe('Inputs!$A$1')
  })
})
