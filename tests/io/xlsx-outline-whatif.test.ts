import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import type { SheetOutline } from '../../src/tools/outline/logic'
import { FileReport } from '../../src/io/index'
import { exportWorkbook, importBytes, readParts } from './helpers'

/** Outline groups and what-if state built the way the app builds them (not read from an Excel file first). */

const cells = (rows: number, columns: number) => {
  const out: Record<number, Record<number, { v: number; t: number }>> = {}
  for (let r = 0; r < rows; r++) {
    out[r] = {}
    for (let c = 0; c < columns; c++) out[r][c] = { v: r * 10 + c, t: 2 }
  }
  return out
}

function workbook(resources: Record<string, unknown>, sheet: Record<string, unknown> = {}): IWorkbookData {
  return {
    id: 'wb', name: 'Book', appVersion: '1', locale: 'enUS', styles: {},
    sheetOrder: ['s1'],
    sheets: { s1: { id: 's1', name: 'Model', cellData: cells(12, 8), ...sheet } },
    resources: Object.entries(resources).map(([name, value]) => ({ name, data: JSON.stringify(value) })),
  } as unknown as IWorkbookData
}

describe('outline groups to .xlsx and back', () => {
  const outline: SheetOutline = {
    // Rows 2-7 level 1 with 3-4 at level 2 (collapsed), summaries above (Excel: summaryBelow="0").
    rows: { levels: [[2, 2, 1], [3, 4, 2], [5, 7, 1]], collapsed: [[2, 3]], hidden: [[3, 4, 1]], summaryAfter: false },
    // Columns C-E level 1, collapsed, summary to the right (column F).
    columns: { levels: [[2, 4, 1]], collapsed: [[1, 2]], hidden: [[2, 4, 1]], summaryAfter: true },
  }
  const book = workbook({ SHEET_DATA_TOOLS_PLUGIN: { sheets: { s1: { outline } }, customLists: [] } }, { rowData: { 3: { hd: 1 }, 4: { hd: 1 } }, columnData: { 2: { hd: 1 }, 3: { hd: 1 }, 4: { hd: 1 } } })

  it('writes row/col outline levels, hidden and collapsed flags, sheetFormatPr levels and outlinePr', async () => {
    const sheet = await (await readParts(await exportWorkbook(book))).text('xl/worksheets/sheet1.xml')
    const row = (r: number) => new RegExp(`<row r="${r}"[^>]*>`).exec(sheet)?.[0] ?? ''
    expect(row(3)).toContain('outlineLevel="1"')
    expect(row(3)).toContain('collapsed="1"') // the summary row above the collapsed level-2 group
    expect(row(4)).toMatch(/outlineLevel="2"/)
    expect(row(4)).toMatch(/hidden="1"/)
    expect(row(5)).toMatch(/outlineLevel="2"/)
    expect(row(6)).toMatch(/outlineLevel="1"/)
    expect(row(6)).not.toMatch(/hidden="1"/)
    expect(sheet).toMatch(/<col min="3" max="5"[^>]*outlineLevel="1"[^>]*hidden="1"|<col min="3" max="5"[^>]*hidden="1"[^>]*outlineLevel="1"/)
    expect(sheet).toMatch(/<col min="6" max="6"[^>]*collapsed="1"/)
    expect(sheet).toMatch(/<sheetFormatPr[^>]*outlineLevelRow="2"/)
    expect(sheet).toMatch(/<sheetFormatPr[^>]*outlineLevelCol="1"/)
    expect(sheet).toContain('<outlinePr summaryBelow="0" summaryRight="1"/>')
  })

  it('reads the same outline back', async () => {
    const back = await importBytes('book.xlsx', await exportWorkbook(book))
    const read = back.resource<{ sheets: Record<string, { outline: SheetOutline }> }>('SHEET_DATA_TOOLS_PLUGIN')!
    expect(read.sheets[back.sheet('Model').id as string].outline).toEqual(outline)
    expect(back.report.items.some((item) => item.part === 'Outline')).toBe(true)
  })

  it('flattens groups deeper than Excel\'s 7 levels, with a report line', async () => {
    const deep: SheetOutline = { rows: { levels: [[1, 1, 8]], collapsed: [], hidden: [], summaryAfter: true }, columns: { levels: [], collapsed: [], hidden: [], summaryAfter: true } }
    const report = new FileReport()
    const sheet = await (await readParts(await exportWorkbook(workbook({ SHEET_DATA_TOOLS_PLUGIN: { sheets: { s1: { outline: deep } }, customLists: [] } }), report))).text('xl/worksheets/sheet1.xml')
    expect(sheet).toMatch(/<row r="2"[^>]*outlineLevel="7"/)
    expect(report.items.map((item) => item.message)).toContain('Groups nested deeper than Excel\'s 7 levels were flattened to level 7')
  })
})

describe('what-if data tables and scenarios to .xlsx and back', () => {
  const ref = (row: number, column: number) => ({ sheetId: 's1', row, column })
  const whatIf = {
    version: 1,
    tables: { s1: [
      // Two-variable: formula at E2, row inputs F2:H2, column inputs E3:E6; row input B1, column input B2.
      { id: 'dt-2d', range: { startRow: 1, endRow: 5, startColumn: 4, endColumn: 7 }, rowInput: ref(0, 1), columnInput: ref(1, 1) },
      // One variable down a column: inputs A9:A11, formula in B8.
      { id: 'dt-col', range: { startRow: 7, endRow: 10, startColumn: 0, endColumn: 1 }, columnInput: ref(2, 1) },
      // One variable along a row: inputs D9:F9, formula in C10.
      { id: 'dt-row', range: { startRow: 8, endRow: 9, startColumn: 2, endColumn: 5 }, rowInput: ref(3, 1) },
    ] },
    scenarios: { s1: [
      { id: 'sc-1', name: 'Best case', cells: [{ row: 0, column: 1, value: 12 }, { row: 1, column: 1, value: 0.25 }], comment: 'Upside', createdAt: 1, modifiedAt: 2 },
      { id: 'sc-2', name: 'Labels', cells: [{ row: 2, column: 1, value: 'High' }, { row: 3, column: 1, value: true }], comment: '', createdAt: 1, modifiedAt: 2 },
    ] },
  }
  const book = workbook({ SHEET_WHATIF_PLUGIN: whatIf })

  it('writes {=TABLE()} as <f t="dataTable"> on the first result cell and <scenarios>', async () => {
    const report = new FileReport()
    const sheet = await (await readParts(await exportWorkbook(book, report))).text('xl/worksheets/sheet1.xml')
    expect(sheet).toMatch(/<c r="F3"[^>]*><f t="dataTable" ref="F3:H6" dt2D="1" dtr="1" r1="B1" r2="B2"\/><v>25<\/v><\/c>/)
    expect(sheet).toMatch(/<c r="B9"[^>]*><f t="dataTable" ref="B9:B11" dt2D="0" dtr="0" r1="B3"\/>/)
    expect(sheet).toMatch(/<c r="D10"[^>]*><f t="dataTable" ref="D10:F10" dt2D="0" dtr="1" r1="B4"\/>/)
    expect(sheet).toContain('<scenarios current="0" show="0" sqref="B1 B2 B3 B4"><scenario name="Best case" count="2" comment="Upside"><inputCells r="B1" val="12"/><inputCells r="B2" val="0.25"/></scenario><scenario name="Labels" count="2"><inputCells r="B3" val="High"/><inputCells r="B4" val="TRUE"/></scenario></scenarios>')
    expect(report.items.map((item) => item.message)).toContain('Data tables were exported as Excel data tables ({=TABLE()})')
  })

  it('reads the same tables and scenarios back', async () => {
    const back = await importBytes('book.xlsx', await exportWorkbook(book))
    const id = back.sheet('Model').id as string
    type Stored = { tables: Record<string, Array<{ id: string }>>; scenarios: Record<string, Array<{ name: string; comment: string; cells: unknown[] }>> }
    const state = back.resource<Stored>('SHEET_WHATIF_PLUGIN')!
    const withSheet = (input?: { row: number; column: number }) => (input ? { sheetId: id, row: input.row, column: input.column } : undefined)
    const strip = <T extends { id: string }>(items: T[]) => items.map(({ id: _id, ...rest }) => JSON.parse(JSON.stringify(rest)))
    expect(strip(state.tables[id])).toEqual(strip(whatIf.tables.s1.map((t) => ({ ...t, rowInput: withSheet(t.rowInput), columnInput: withSheet(t.columnInput) }))))
    expect(state.scenarios[id].map((s) => [s.name, s.comment, s.cells])).toEqual(whatIf.scenarios.s1.map((s) => [s.name, s.comment, s.cells]))
    // The interior keeps its values and holds no cell formula.
    expect(back.sheet('Model').cellData![2][5]).toMatchObject({ v: 25 })
    expect(back.sheet('Model').cellData![2][5].f).toBeUndefined()
  })

  it('exports a table whose input is on another sheet as values, with a report line', async () => {
    const report = new FileReport()
    const other = { ...whatIf, tables: { s1: [{ id: 'x', range: { startRow: 7, endRow: 10, startColumn: 0, endColumn: 1 }, columnInput: { sheetId: 'elsewhere', row: 0, column: 0 } }] }, scenarios: {} }
    const sheet = await (await readParts(await exportWorkbook(workbook({ SHEET_WHATIF_PLUGIN: other }), report))).text('xl/worksheets/sheet1.xml')
    expect(sheet).not.toContain('dataTable')
    expect(report.items.map((item) => item.message).join('\n')).toMatch(/input cell is on another sheet was exported as values/)
  })
})
