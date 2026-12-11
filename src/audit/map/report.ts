/**
 * The Trace This Number report: the trace tree (trace-tree.ts) laid out as the
 * cells of a new sheet. Pure: the caller supplies sheet names, values and shares,
 * and inserts the sheet (runtime.tsx, one undo step).
 *
 *   Trace of Sheet1!B10                       (title)
 *   value, formula, when                      (notes, and what the caps cut)
 *   Level | Cell | Label | Formula | Value | Share | Note
 *   0     | Sheet1!B10 (link) | Net · 2025 | =B8-B9 | 61.75 | |
 *   1     |   Sheet1!B8 (link)  | …
 *
 * Each Cell entry is indented by its level and links back to the cell (Univer's
 * in-cell hyperlink, `#gid=<sheetId>&range=A1`, which also exports to .xlsx).
 */
import type { ICellData, IDocumentData, IStyleData } from '@univerjs/presets'
import { columnLabel } from '../formula/parse'
import type { GraphRange } from '../graph'
import type { TraceTree } from './trace-tree'

export type ReportValue = string | number | boolean | null

export interface TraceReportInput {
  tree: TraceTree
  /** The traced cell as text, `Sheet1!B10`. */
  title: string
  sheetName(sheetId: string): string
  /** Calculated value of a one-cell row; null for ranges. */
  values: ReportValue[]
  shares: Array<number | null>
  caps: { maxDepth: number; maxRows: number; maxCellsPerRange: number }
  /** When the report was made, as text. */
  when: string
}

export const REPORT_STYLES: Record<string, IStyleData> = {
  'trace-title': { bl: 1, fs: 14 },
  'trace-note': { it: 1, cl: { rgb: '#666666' } },
  'trace-header': { bl: 1, bg: { rgb: '#DDE6F0' } },
  'trace-link': { cl: { rgb: '#1155CC' }, ul: { s: 1 } },
  'trace-root': { bl: 1, cl: { rgb: '#1155CC' }, ul: { s: 1 } },
  'trace-share': { n: { pattern: '0.0%' } },
  'trace-warn': { cl: { rgb: '#9C5700' } },
  'trace-number': { n: { pattern: 'General' } },
}

export const HEADER = ['Level', 'Cell', 'Label', 'Formula', 'Value', 'Share', 'Note'] as const
/** Rows above the table. */
export const TABLE_ROW = 5
export const REPORT_WIDTHS = [48, 220, 200, 280, 110, 70, 240]

const quote = (name: string) => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`)

export function rangeAddress(range: GraphRange): string {
  const a = `${columnLabel(range.startColumn)}${range.startRow + 1}`
  const b = `${columnLabel(range.endColumn)}${range.endRow + 1}`
  return a === b ? a : `${a}:${b}`
}

/** A cell whose whole text links to a range of the workbook. */
export function linkedText(text: string, range: GraphRange, id: string, style: string): ICellData {
  const doc = {
    id: 'd',
    documentStyle: {},
    body: {
      dataStream: `${text}\r\n`,
      textRuns: [],
      paragraphs: [{ startIndex: text.length }],
      customRanges: [{ startIndex: 0, endIndex: Math.max(0, text.length - 1), rangeId: id, rangeType: 0, properties: { url: `#gid=${range.sheetId}&range=${rangeAddress(range)}` } }],
    },
  } as unknown as IDocumentData
  return { v: text, t: 1, p: doc, s: style }
}

const valueCell = (value: ReportValue): ICellData => {
  if (value === null) return {}
  if (typeof value === 'number') return { v: value, t: 2, s: 'trace-number' }
  if (typeof value === 'boolean') return { v: value ? 1 : 0, t: 3 }
  return { v: value, t: 1 }
}

/** Cell data of the report sheet, row by row. */
export function traceReportCells(input: TraceReportInput): Record<number, Record<number, ICellData>> {
  const { tree, caps } = input
  const cells: Record<number, Record<number, ICellData>> = {}
  const put = (row: number, column: number, cell: ICellData) => ((cells[row] ??= {})[column] = cell)
  const text = (row: number, column: number, value: string, style?: string) => put(row, column, { v: value, t: 1, ...(style ? { s: style } : {}) })

  text(0, 0, `Trace of ${input.title}`, 'trace-title')
  const root = tree.rows[0]
  const rootValue = input.values[0]
  text(1, 0, `Value ${rootValue === null ? '(empty)' : String(rootValue)}${root?.formula ? `, formula ${root.formula}` : ''}. Everything that feeds it, ${input.when}. Click a cell to go to it.`, 'trace-note')
  text(2, 0, 'Share: the part of the cell above that comes from this input, where that cell is a plain sum (or product: share of its logarithm) of its inputs.', 'trace-note')
  const cut: string[] = []
  if (tree.truncated.depth) cut.push(`stopped at ${caps.maxDepth} levels deep`)
  if (tree.truncated.rows) cut.push(`stopped at ${caps.maxRows.toLocaleString('en-US')} rows`)
  if (tree.truncated.ranges) cut.push(`lists at most ${caps.maxCellsPerRange} cells per range`)
  if (tree.loops) cut.push(`${tree.loops} circular reference${tree.loops === 1 ? '' : 's'} marked "loop"`)
  if (cut.length) text(3, 0, `This report ${cut.join('; ')}.`, 'trace-warn')

  HEADER.forEach((title, column) => text(TABLE_ROW - 1, column, title, 'trace-header'))
  const sheetOfRoot = root?.range.sheetId
  tree.rows.forEach((row, i) => {
    const r = TABLE_ROW + i
    const name = input.sheetName(row.range.sheetId)
    const reference = `${quote(name)}!${rangeAddress(row.range)}`
    put(r, 0, { v: row.level, t: 2 })
    put(r, 1, linkedText(`${'   '.repeat(row.level)}${reference}`, row.range, `trace-${i}`, i === 0 ? 'trace-root' : 'trace-link'))
    if (row.label) text(r, 2, row.label)
    // Formula text, stored as text so it is shown, not calculated.
    if (row.formula) text(r, 3, row.formula)
    if (row.kind === 'cell') put(r, 4, valueCell(input.values[i] ?? null))
    const share = input.shares[i]
    if (share !== null && share !== undefined) put(r, 5, { v: share, t: 2, s: 'trace-share' })
    const notes: string[] = []
    if (row.kind === 'range') notes.push(`range${row.more ? `, ${row.more.toLocaleString('en-US')} more cells not listed` : ''}`)
    if (row.cycle) notes.push('loop: this cell is already above, so it depends on itself')
    if (row.repeatOf !== undefined) notes.push(`see row ${TABLE_ROW + row.repeatOf + 1} for what feeds it`)
    if (row.dynamic) notes.push('reached through OFFSET/INDIRECT (as last calculated)')
    if (row.depthCut) notes.push('not followed further (depth limit)')
    if (row.range.sheetId !== sheetOfRoot && i > 0 && tree.rows[row.parent]?.range.sheetId !== row.range.sheetId) notes.push('on another sheet')
    if (notes.length) text(r, 6, notes.join('; '), row.cycle ? 'trace-warn' : undefined)
  })
  return cells
}
