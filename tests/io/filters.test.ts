import { describe, expect, it } from 'vitest'
import { hasOpenpyxl, importFixture, openpyxl, readParts, roundTrip } from './helpers'

const RESOURCE = 'SHEET_FILTER_PLUGIN'
type Filter = { ref: Record<string, number>; filterColumns: Array<Record<string, unknown>>; cachedFilteredOut: number[] }

describe('AutoFilter', () => {
  it('imports values and custom criteria with sheet column ids, and the rows the filter hid', async () => {
    const book = await importFixture('filters.xlsx')
    const filter = book.resource<Record<string, Filter>>(RESOURCE)![book.sheet('Data').id as string]
    expect(filter.ref).toMatchObject({ startRow: 0, endRow: 6, startColumn: 0, endColumn: 2 })
    expect(filter.filterColumns).toEqual([
      { colId: 1, filters: { filters: ['North', 'South'] } },
      { colId: 2, customFilters: { and: 1, customFilters: [{ val: 15, operator: 'greaterThan' }, { val: 80, operator: 'lessThan' }] } },
    ])
    expect(filter.cachedFilteredOut).toEqual([4, 5, 6])
    const extras = book.resource<{ sheets: Record<string, { sortState?: string; filter?: { columns: Record<string, string> } }> }>('SHEET_XLSX_EXTRAS_PLUGIN')!
    expect(extras.sheets[book.sheet('Data').id as string].sortState).toContain('descending="1"')
    // Top 10 is not something Univer applies: kept for export.
    expect(extras.sheets[book.sheet('Top').id as string].filter?.columns[0]).toContain('<top10')
    expect(book.report.items.some((item) => item.part === 'Filters' && item.severity === 'approximated')).toBe(true)
  })

  it('exports the filter, kept criteria, sort state and _FilterDatabase name', async () => {
    const second = await roundTrip(await importFixture('filters.xlsx'))
    const parts = await readParts(second.bytes)
    const data = await parts.text('xl/worksheets/sheet1.xml')
    expect(data).toContain('<autoFilter ref="A1:C7"><filterColumn colId="1"><filters><filter val="North"/><filter val="South"/></filters></filterColumn><filterColumn colId="2"><customFilters and="1"><customFilter operator="greaterThan" val="15"/><customFilter operator="lessThan" val="80"/></customFilters></filterColumn><sortState')
    expect(await parts.text('xl/worksheets/sheet2.xml')).toMatch(/<autoFilter ref="A1:A6"><filterColumn colId="0"[^>]*><top10 (top="1" )?val="2"\/><\/filterColumn><\/autoFilter>/)
    expect(await parts.text('xl/workbook.xml')).toContain('<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Data!$A$1:$C$7</definedName>')
  })

  it.skipIf(!hasOpenpyxl)('is read by openpyxl', async () => {
    const { bytes } = await roundTrip(await importFixture('filters.xlsx'))
    const result = openpyxl<Record<string, unknown>>(bytes, [
      'ws = openpyxl.load_workbook(path)["Data"]',
      'af = ws.auto_filter',
      'print(json.dumps({"ref": af.ref, "cols": [c.colId for c in af.filterColumn], "vals": af.filterColumn[0].filters.filter, "hidden": [r for r in range(1, 8) if ws.row_dimensions[r].hidden]}))',
    ].join('\n'))
    expect(result).toEqual({ ref: 'A1:C7', cols: [1, 2], vals: ['North', 'South'], hidden: [5, 6, 7] })
  })
})
