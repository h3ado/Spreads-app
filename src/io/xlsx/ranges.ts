import { columnIndex, type CellRange, rangeName } from '../a1'

/** Range lists (`sqref="A1:B2 D4"`), whole rows and columns included. */

export const MAX_ROW = 1048575
export const MAX_COLUMN = 16383

export interface SheetRange extends CellRange {
  /** Univer's RANGE_TYPE: 0 normal, 1 whole rows, 2 whole columns, 3 whole sheet. */
  rangeType?: number
}

/** One A1 area: A1, A1:B2, A:C, 3:5. */
export function parseArea(text: string): SheetRange | null {
  const area = text.replace(/\$/g, '').trim().toUpperCase()
  let m = /^([A-Z]{1,3})(\d+)(?::([A-Z]{1,3})(\d+))?$/.exec(area)
  if (m) {
    const r1 = Number(m[2]) - 1
    const c1 = columnIndex(m[1])
    const r2 = m[4] ? Number(m[4]) - 1 : r1
    const c2 = m[3] ? columnIndex(m[3]) : c1
    return { startRow: Math.min(r1, r2), endRow: Math.max(r1, r2), startColumn: Math.min(c1, c2), endColumn: Math.max(c1, c2), rangeType: 0 }
  }
  m = /^([A-Z]{1,3}):([A-Z]{1,3})$/.exec(area)
  if (m) {
    const [a, b] = [columnIndex(m[1]), columnIndex(m[2])]
    return { startRow: 0, endRow: MAX_ROW, startColumn: Math.min(a, b), endColumn: Math.max(a, b), rangeType: 2 }
  }
  m = /^(\d+):(\d+)$/.exec(area)
  if (m) {
    const [a, b] = [Number(m[1]) - 1, Number(m[2]) - 1]
    return { startRow: Math.min(a, b), endRow: Math.max(a, b), startColumn: 0, endColumn: MAX_COLUMN, rangeType: 1 }
  }
  return null
}

/** The areas of a chart or name reference, `Sheet1!$A$1` or `(Sheet1!$A$1:$A$3,'P, L'!$A$5)`: commas inside a quoted sheet name do not split. */
export function splitAreas(formula: string): string[] {
  const text = formula.trim()
  const inner = text.startsWith('(') && text.endsWith(')') ? text.slice(1, -1) : text
  return (inner.match(/(?:'(?:[^']|'')*'|[^,'])+/g) ?? []).map((area) => area.trim()).filter(Boolean)
}

export function parseSqref(text: string | null | undefined): SheetRange[] {
  if (!text) return []
  return text.split(/[\s,]+/).map(parseArea).filter((range): range is SheetRange => range !== null)
}

export function areaOut(range: CellRange & { rangeType?: number }): string {
  const wholeColumns = range.rangeType === 2 || (range.startRow === 0 && range.endRow >= MAX_ROW)
  const wholeRows = range.rangeType === 1 || (range.startColumn === 0 && range.endColumn >= MAX_COLUMN)
  if (wholeColumns && !wholeRows) {
    const a = rangeName({ ...range, startRow: 0, endRow: 0 }).replace(/\d+/g, '')
    const parts = a.split(':')
    return `${parts[0]}:${parts[1] ?? parts[0]}`
  }
  if (wholeRows && !wholeColumns) return `${range.startRow + 1}:${range.endRow + 1}`
  return rangeName({
    startRow: Math.min(range.startRow, MAX_ROW),
    endRow: Math.min(range.endRow, MAX_ROW),
    startColumn: Math.min(range.startColumn, MAX_COLUMN),
    endColumn: Math.min(range.endColumn, MAX_COLUMN),
  })
}

export function sqrefOut(ranges: Array<CellRange & { rangeType?: number }>): string {
  return ranges.map(areaOut).join(' ')
}

/** Absolute form for formulas: $A$1:$B$2. */
export function absoluteArea(range: CellRange): string {
  return areaOut(range).replace(/([A-Z]+)(\d+)/g, '$$$1$$$2').replace(/^([A-Z]+):([A-Z]+)$/, '$$$1:$$$2')
}
