/**
 * The difference report as a table, written as .csv text or as a workbook
 * (one "Differences" sheet listing each difference, one "Summary" sheet with
 * the counts per sheet) that the xlsx exporter turns into an .xlsx file.
 * Pure: no engine, no DOM.
 */
import type { IWorkbookData } from '@univerjs/presets'
import { type CompareResult, DIFFERENCE_KINDS, KIND_LABEL } from './compare'

export const REPORT_COLUMNS = ['Sheet', 'Cell', 'Was at', 'Kind', 'Before', 'After', 'Detail'] as const

export function reportRows(result: CompareResult): string[][] {
  return result.differences.map((d) => [d.sheet, d.address ?? '', d.beforeAddress ?? '', KIND_LABEL[d.kind], d.before, d.after, d.detail ?? ''])
}

function csvField(value: string): string {
  return /[",\r\n]/.test(value) || /^\s|\s$/.test(value) ? `"${value.replace(/"/g, '""')}"` : value
}

/** CSV with a header row; CRLF line ends as Excel writes them. */
export function reportCsv(result: CompareResult): string {
  return [REPORT_COLUMNS as readonly string[], ...reportRows(result)].map((row) => row.map(csvField).join(',')).join('\r\n') + '\r\n'
}

/** A workbook holding the report: "Summary" (counts per sheet and kind) and "Differences" (one row each). */
export function reportWorkbook(result: CompareResult, labels: { before: string; after: string }): IWorkbookData {
  type Cell = { v: string | number; s?: string }
  const header = 'hdr'
  const grid = (rows: Array<Array<string | number>>, headerRows = 1) => {
    const cellData: Record<number, Record<number, Cell>> = {}
    rows.forEach((row, r) => {
      const line: Record<number, Cell> = {}
      row.forEach((value, c) => {
        if (value === '') return
        line[c] = r < headerRows ? { v: value, s: header } : { v: value }
      })
      cellData[r] = line
    })
    return cellData
  }
  const kinds = DIFFERENCE_KINDS.filter(({ kind }) => result.counts[kind])
  const summaryRows: Array<Array<string | number>> = [
    ['Compared', labels.before, '→', labels.after],
    [],
    ['Sheet', 'Status', 'Total', ...kinds.map(({ label }) => label)],
    ...result.sheets.map((sheet) => [
      sheet.previousName ? `${sheet.name} (was ${sheet.previousName})` : sheet.name,
      sheet.status,
      sheet.total,
      ...kinds.map(({ kind }) => sheet.counts[kind] ?? 0),
    ]),
    ['All sheets', '', result.total, ...kinds.map(({ kind }) => result.counts[kind] ?? 0)],
  ]
  const summaryCells = grid(summaryRows, 0)
  for (const c of Object.keys(summaryCells[2] ?? {})) summaryCells[2][Number(c)].s = header
  const rows = [REPORT_COLUMNS as readonly string[] as string[], ...reportRows(result)]
  const widths = [18, 10, 10, 18, 40, 40, 30]
  return {
    id: `compare-report-${Date.now().toString(36)}`,
    name: 'Compare report',
    appVersion: '',
    locale: 'enUS' as IWorkbookData['locale'],
    styles: { [header]: { bl: 1, bg: { rgb: '#E7EEF7' } } },
    sheetOrder: ['summary', 'differences'],
    sheets: {
      summary: {
        id: 'summary',
        name: 'Summary',
        rowCount: Math.max(100, summaryRows.length + 5),
        columnCount: Math.max(20, kinds.length + 4),
        cellData: summaryCells,
        columnData: { 0: { w: 200 } },
      },
      differences: {
        id: 'differences',
        name: 'Differences',
        rowCount: Math.max(100, rows.length + 5),
        columnCount: 10,
        cellData: grid(rows),
        columnData: Object.fromEntries(widths.map((w, i) => [i, { w: w * 7 }])),
        freeze: { xSplit: 0, ySplit: 1, startRow: 1, startColumn: 0 },
      },
    },
    resources: [],
  } as unknown as IWorkbookData
}
