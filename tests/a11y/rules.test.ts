import type { ICellData, IWorksheetData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { altTextRule, classifyDrawing } from '../../src/a11y/rules/alt-text'
import { colorOnlyRule } from '../../src/a11y/rules/color-only'
import { type A11ySnapshot, cellsToRanges } from '../../src/a11y/rules/context'
import { contrastRule } from '../../src/a11y/rules/contrast'
import { checkWorkbook } from '../../src/a11y/rules'
import { linkTextRule, unclearLinkText } from '../../src/a11y/rules/links'
import { mergedCellsRule } from '../../src/a11y/rules/merged'
import { emptySheetRule, isDefaultSheetName, sheetNameRule } from '../../src/a11y/rules/sheets'
import { tableBlankRule, tableHeaderRule } from '../../src/a11y/rules/tables'

type Cell = ICellData | string | number
const range = (startRow: number, startColumn: number, endRow = startRow, endColumn = startColumn) => ({ startRow, endRow, startColumn, endColumn })

function sheet(name: string, rows: Cell[][] = [], extra: Partial<IWorksheetData> = {}): Partial<IWorksheetData> {
  const cellData: Record<number, Record<number, ICellData>> = {}
  rows.forEach((row, r) => row.forEach((value, c) => {
    if (value === '' || value === null || value === undefined) return
    ;(cellData[r] ??= {})[c] = typeof value === 'object' ? value : { v: value }
  }))
  return { name, cellData: cellData as IWorksheetData['cellData'], ...extra }
}

function book(sheets: Record<string, Partial<IWorksheetData>>, resources: Record<string, unknown> = {}, styles: A11ySnapshot['styles'] = {}): A11ySnapshot {
  return {
    sheetOrder: Object.keys(sheets),
    sheets: sheets as A11ySnapshot['sheets'],
    styles,
    resources: Object.entries(resources).map(([name, data]) => ({ name, data: JSON.stringify(data) })),
  }
}

const drawings = (sheetId: string, list: Array<Record<string, unknown>>) => ({
  SHEET_DRAWING_PLUGIN: { [sheetId]: { data: Object.fromEntries(list.map((d) => [d.drawingId, d])), order: list.map((d) => d.drawingId) } },
})

describe('missing alternative text', () => {
  const objects = [
    { drawingId: 'pic', drawingType: 0, title: 'Picture 1' },
    { drawingId: 'pic-ok', drawingType: 0, title: 'Logo', description: 'Company logo' },
    { drawingId: 'chart', drawingType: 8, componentKey: 'sheet-chart', data: { spec: { type: 'column', title: 'Revenue' } } },
    { drawingId: 'chart-deco', drawingType: 8, componentKey: 'sheet-chart', data: { spec: { type: 'line', title: null } }, decorative: true },
    { drawingId: 'shape', drawingType: 8, componentKey: 'sheet-object', data: { object: { type: 'shape', name: 'Arrow 2', text: null } } },
    { drawingId: 'textbox', drawingType: 8, componentKey: 'sheet-object', data: { object: { type: 'shape', name: 'TextBox 1', text: { text: 'Read me' } } } },
    { drawingId: 'control', drawingType: 8, componentKey: 'sheet-object', data: { object: { type: 'control', name: 'Check Box 1' } } },
    { drawingId: 'camera', drawingType: 8, componentKey: 'sheet-object', data: { object: { type: 'picture', name: 'Picture 3' } } },
    { drawingId: 'slicer', drawingType: 8, componentKey: 'sheet-data-slicer', data: { slicer: { column: 'Region' } } },
  ]

  it('reports pictures, charts, shapes, linked pictures and slicers without alt text', () => {
    const issues = altTextRule(book({ s1: sheet('Sheet1') }, drawings('s1', objects)))
    expect(issues.map((i) => i.objectId)).toEqual(['pic', 'chart', 'shape', 'camera', 'slicer'])
    expect(issues.every((i) => i.severity === 'error' && i.fix?.kind === 'altText')).toBe(true)
    expect(issues.find((i) => i.objectId === 'chart')?.message).toBe('The chart "Revenue" has no alternative text.')
  })

  it('skips decorative objects, form controls and shapes that hold text; whitespace is not alt text', () => {
    expect(classifyDrawing({ drawingId: 'x', componentKey: 'sheet-object', data: { object: { type: 'control' } } })).toBeNull()
    expect(classifyDrawing({ drawingId: 'x', drawingType: 8, componentKey: 'unknown' })).toBeNull()
    const issues = altTextRule(book({ s1: sheet('Sheet1') }, drawings('s1', [{ drawingId: 'p', drawingType: 0, description: '   ' }])))
    expect(issues).toHaveLength(1)
  })
})

describe('tables', () => {
  const table = (options: Record<string, unknown> = {}) => ({
    SHEET_TABLE_PLUGIN: { s1: { tables: [{ id: 't1', name: 'Sales', range: range(0, 0, 5, 2), options: { showHeader: true, ...options } }] } },
  })

  it('reports a table whose header row is off', () => {
    const issues = tableHeaderRule(book({ s1: sheet('Data', [['Region', 'Units', 'Price'], ['East', 1, 2]]) }, table({ showHeader: false })))
    expect(issues).toHaveLength(1)
    expect(issues[0]).toMatchObject({ rule: 'table-header', severity: 'error', message: 'Table "Sales" has no header row.' })
  })

  it('reports blank header cells and accepts a full header', () => {
    expect(tableHeaderRule(book({ s1: sheet('Data', [['Region', 'Units', 'Price']]) }, table()))).toEqual([])
    const issues = tableHeaderRule(book({ s1: sheet('Data', [['Region', '', '']]) }, table()))
    expect(issues).toHaveLength(1)
    expect(issues[0].message).toBe('Table "Sales" has blank header cells (columns B, C).')
  })

  it('reports blank rows between data and empty columns, but not trailing rows or a new empty table', () => {
    const rows: Cell[][] = [['Region', 'Units', 'Notes'], ['East', 1, ''], ['', '', ''], ['West', 2, ''], ['', '', ''], ['', '', '']]
    const issues = tableBlankRule(book({ s1: sheet('Data', rows) }, table()))
    expect(issues.map((i) => i.target)).toEqual(['A3:C3', 'C1:C6'])
    expect(issues.every((i) => i.severity === 'warning')).toBe(true)
    expect(tableBlankRule(book({ s1: sheet('Data', [['Region', 'Units', 'Notes']]) }, table()))).toEqual([])
  })
})

describe('merged cells', () => {
  it('reports each merged area with an Unmerge fix, saying when it is inside a table', () => {
    const data = sheet('Report', [['Title']], { mergeData: [range(0, 0, 0, 3), range(5, 0, 6, 0)] })
    const issues = mergedCellsRule(book({ s1: data }, { SHEET_TABLE_PLUGIN: { s1: { tables: [{ id: 't', name: 'T', range: range(4, 0, 8, 2) }] } } }))
    expect(issues.map((i) => i.target)).toEqual(['A1:D1', 'A6:A7'])
    expect(issues[0].message).toBe('Cells A1:D1 are merged.')
    expect(issues[1].message).toBe('Merged cells A6:A7 inside table "T".')
    expect(issues[0].fix).toEqual({ kind: 'unmerge' })
  })
})

describe('text contrast', () => {
  const styled = (v: string, s: object): ICellData => ({ v, s: s as ICellData['s'] })

  it('reports grey text on white below 4.5:1 with the nearest passing colour', () => {
    const data = sheet('Sheet1', [[styled('faint', { cl: { rgb: '#999999' } }), styled('fine', { cl: { rgb: '#767676' } })]])
    const issues = contrastRule(book({ s1: data }))
    expect(issues).toHaveLength(1)
    expect(issues[0]).toMatchObject({ target: 'A1', severity: 'warning' })
    expect(issues[0].message).toContain('2.84:1')
    expect(issues[0].fix?.kind).toBe('fontColor')
  })

  it('uses 3:1 for large or bold 14 pt text, resolves style ids, and merges neighbouring cells', () => {
    const grey = { cl: { rgb: '#949494' } } // 3.03:1 on white
    const styles = { big: { ...grey, fs: 18 }, small: grey }
    const data = sheet('Sheet1', [
      [{ v: 'Heading', s: 'big' }, { v: 'Body', s: 'small' }, { v: 'More', s: 'small' }],
      ['', { v: 'Body', s: 'small' }, { v: 'More', s: 'small' }],
    ])
    const issues = contrastRule(book({ s1: data }, {}, styles as A11ySnapshot['styles']))
    expect(issues.map((i) => i.target)).toEqual(['B1:C2'])
  })

  it('checks text against the cell fill and ignores blank cells', () => {
    const data = sheet('Sheet1', [[styled('white on yellow', { cl: { rgb: '#ffffff' }, bg: { rgb: '#ffff00' } }), { s: { bg: { rgb: '#000000' } } as ICellData['s'] } as ICellData]])
    const issues = contrastRule(book({ s1: data }))
    expect(issues.map((i) => i.target)).toEqual(['A1'])
  })

  it('groups cells into rectangles', () => {
    expect(cellsToRanges([{ row: 0, column: 0 }, { row: 0, column: 1 }, { row: 1, column: 0 }, { row: 1, column: 1 }, { row: 3, column: 5 }])).toEqual([range(0, 0, 1, 1), range(3, 5)])
  })
})

describe('hyperlink text', () => {
  const link = (text: string, url: string): ICellData => ({
    v: text,
    p: { id: 'd', documentStyle: {}, body: { dataStream: `${text}\r\n`, customRanges: [{ startIndex: 0, endIndex: text.length - 1, rangeId: 'l', rangeType: 0, properties: { url } }] } } as ICellData['p'],
  })

  it('flags vague text and raw addresses', () => {
    expect(unclearLinkText('Click here')).toBe('says only "Click here"')
    expect(unclearLinkText('read more.')).toBe('says only "read more."')
    expect(unclearLinkText('https://example.com/report')).toBe('shows the raw address')
    expect(unclearLinkText('example.com/', 'example.com')).toBe('shows the raw address')
    expect(unclearLinkText('2024 sales report', 'https://example.com')).toBeNull()
  })

  it('reads links in rich text and HYPERLINK formulas', () => {
    const data = sheet('Links', [[link('Click here', 'https://example.com')], [link('Annual report', 'https://example.com/a')], [{ f: '=HYPERLINK("https://example.com")', v: 'https://example.com' }]])
    const issues = linkTextRule(book({ s1: data }))
    expect(issues.map((i) => i.target)).toEqual(['A1', 'A3'])
    expect(issues[0].message).toBe('The link in A1 says only "Click here".')
  })
})

describe('colour as the only signal', () => {
  const red = { bg: { rgb: '#ff0000' } }
  const fill = (v: string | number, s?: object): ICellData => (s ? { v, s: s as ICellData['s'] } : { v })

  it('reports numbers marked only by a fill', () => {
    const data = sheet('Budget', [['Item', 'Spend'], ['Rent', 100], ['Food', fill(900, red)], ['Fun', fill(800, red)], ['Travel', 200], ['Car', 300]])
    const issues = colorOnlyRule(book({ s1: data }))
    expect(issues).toHaveLength(1)
    expect(issues[0]).toMatchObject({ severity: 'tip', target: 'B2:B6' })
  })

  it('accepts colours that a status column also says in words, and banded rows', () => {
    const marked = sheet('Tasks', [['Task', 'Status'], ['A', fill('Late', red)], ['B', 'Done'], ['C', fill('Late', red)], ['D', 'Done']])
    expect(colorOnlyRule(book({ s1: marked }))).toEqual([])
    const band = { bg: { rgb: '#eeeeee' } }
    const banded = sheet('Bands', [['N'], [fill(1, band)], [2], [fill(3, band)], [4], [fill(5, band)], [6]])
    expect(colorOnlyRule(book({ s1: banded }))).toEqual([])
  })

  // The finance input convention (src/finance/convention.ts): blue type, cream fill from the model builders.
  const input = { cl: { rgb: '#0000FF' }, bg: { rgb: '#FFF8DC' } }
  const colouredInput = { cl: { rgb: '#0000ff' } } // Finance › Colour by Type: blue type, no fill
  const formula = (v: number): ICellData => ({ v, f: '=1', s: { cl: { rgb: '#000000' } } })

  it('skips cells following the finance input convention (model builders and Colour by Type)', () => {
    const model = sheet('Assumptions', [
      ['Driver', '2024A', '2025A', '2026E'],
      ['Revenue', fill(100, input), fill(110, input), formula(115)],
      ['Growth', formula(0.1), formula(0.1), fill(0.05, input)],
      ['COGS %', fill(0.6, input), fill(0.6, input), fill(0.6, input)],
      ['Capex', fill(5, input), formula(6), formula(6)],
      ['Tax rate', fill(0.25, input), fill(0.25, colouredInput), formula(0.25)],
    ])
    expect(colorOnlyRule(book({ s1: model }))).toEqual([])
    // Shared styles (by id) resolve the same way.
    const shared = sheet('Shared', [['Value'], [{ v: 1, s: 'in' }], [formula(2)], [{ v: 3, s: 'in' }], [formula(4)]])
    expect(colorOnlyRule(book({ s1: shared }, {}, { in: input as never }))).toEqual([])
  })

  it('still reports a colour that means something, next to finance inputs or on blue type', () => {
    // Red fills marking values among builder inputs: still colour only.
    const mixed = sheet('Model', [['Line', 'Value'], ['A', fill(1, input)], ['B', fill(2, red)], ['C', fill(3, input)], ['D', fill(4, red)], ['E', 5]])
    expect(colorOnlyRule(book({ s1: mixed }))).toMatchObject([{ rule: 'color-only', target: 'B3:B6' }])
    // Blue type with another fill is not the convention: the fill counts.
    const blueOnRed = { cl: { rgb: '#0000FF' }, bg: { rgb: '#ff0000' } }
    const flagged = sheet('Spend', [['Item', 'Spend'], ['Rent', 100], ['Food', fill(900, blueOnRed)], ['Fun', fill(800, blueOnRed)], ['Travel', 200], ['Car', 300]])
    expect(colorOnlyRule(book({ s1: flagged }))).toMatchObject([{ target: 'B2:B6' }])
  })
})

describe('sheet tips', () => {
  it('recognises default names', () => {
    expect(isDefaultSheetName('Sheet1')).toBe(true)
    expect(isDefaultSheetName('Sheet 12')).toBe(true)
    expect(isDefaultSheetName('Sales')).toBe(false)
  })

  it('reports default names of sheets with content, and empty sheets, only in workbooks with several sheets', () => {
    expect(sheetNameRule(book({ s1: sheet('Sheet1', [['x']]) }))).toEqual([])
    const snap = book({ s1: sheet('Sheet1', [['x']]), s2: sheet('Sales', [['y']]), s3: sheet('Sheet3') })
    expect(sheetNameRule(snap).map((i) => i.target)).toEqual(['Sheet1'])
    expect(sheetNameRule(snap)[0].fix).toEqual({ kind: 'renameSheet' })
    expect(emptySheetRule(snap).map((i) => i.target)).toEqual(['Sheet3'])
    // Hidden sheets are not counted or reported.
    expect(emptySheetRule(book({ s1: sheet('A', [['x']]), s2: sheet('B', [], { hidden: 1 }) }))).toEqual([])
  })
})

describe('the whole check', () => {
  it('a blank new workbook is good to go', () => {
    const result = checkWorkbook(book({ s1: sheet('Sheet1') }))
    expect(result).toMatchObject({ errors: 0, warnings: 0, tips: 0, truncated: false })
  })

  it('sorts errors first and counts by severity', () => {
    const snap = book(
      { s1: sheet('Sheet1', [['x']], { mergeData: [range(0, 0, 0, 1)] }), s2: sheet('Sheet2') },
      drawings('s1', [{ drawingId: 'p', drawingType: 0, title: 'Picture 1' }]),
    )
    const result = checkWorkbook(snap)
    expect(result.issues.map((i) => i.severity)).toEqual(['error', 'warning', 'tip', 'tip'])
    expect(result).toMatchObject({ errors: 1, warnings: 1, tips: 2 })
  })
})
