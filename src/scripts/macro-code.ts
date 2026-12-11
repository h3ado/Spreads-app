/**
 * Turns recorded steps (src/scripts/recorder.ts) into a readable script for
 * the workbook API. Pure code: no Univer, no DOM.
 */
import { cellAddress, columnLetters, formatRange } from '../ai/a1'
import type { CellValue, FormatSpec, SortKey } from './protocol'

export interface Bounds {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

export interface SheetRef {
  id: string
  /** Name when the step happened. */
  name: string
}

export type MacroStep =
  | { t: 'values'; sheet: SheetRef; range: Bounds; rows: CellValue[][] }
  | { t: 'format'; sheet: SheetRef; ranges: Bounds[]; format: FormatSpec }
  | { t: 'insertRows' | 'deleteRows' | 'insertColumns' | 'deleteColumns'; sheet: SheetRef; start: number; count: number }
  | { t: 'addSheet'; sheet: SheetRef }
  | { t: 'deleteSheet' | 'activateSheet'; sheet: SheetRef }
  | { t: 'renameSheet'; sheet: SheetRef; name: string }
  | { t: 'sort'; sheet: SheetRef; range: Bounds; keys: SortKey[]; hasHeader: boolean }
  | { t: 'filter'; sheet: SheetRef; range: Bounds }
  | { t: 'removeFilter'; sheet: SheetRef }
  | { t: 'clear'; sheet: SheetRef; ranges: Bounds[]; what: 'all' | 'contents' | 'formats' }
  | { t: 'merge' | 'unmerge'; sheet: SheetRef; ranges: Bounds[] }
  | { t: 'columnWidth'; sheet: SheetRef; start: number; end: number; width: number }
  | { t: 'rowHeight'; sheet: SheetRef; start: number; end: number; height: number }
  | { t: 'freeze'; sheet: SheetRef; rows: number; columns: number }
  | { t: 'tabColor'; sheet: SheetRef; color: string }
  | { t: 'comment'; text: string }

export interface MacroOptions {
  name: string
  /** Sheet that was active when recording started (`workbook.getActiveWorksheet()`). */
  startSheet: SheetRef
  /** "Use relative references": ranges on the start sheet are offsets from the active cell at the start. */
  relative?: { row: number; column: number } | null
  date?: Date
}

const lit = (value: unknown): string => (typeof value === 'string' ? `'${value.replace(/\\/g, '\\\\').replace(/'/g, "\\'").replace(/\n/g, '\\n').replace(/\r/g, '\\r')}'` : JSON.stringify(value))

function rowsLiteral(rows: CellValue[][]): string {
  const body = rows.map((row) => `[${row.map((v) => lit(v === null ? '' : v)).join(', ')}]`)
  const oneLine = `[${body.join(', ')}]`
  return oneLine.length <= 100 ? oneLine : `[\n    ${body.join(',\n    ')},\n  ]`
}

function formatLiteral(format: FormatSpec): string {
  return `{ ${Object.entries(format).map(([k, v]) => `${k}: ${lit(v)}`).join(', ')} }`
}

export function generateMacro(steps: MacroStep[], options: MacroOptions): string {
  const d = options.date ?? new Date()
  const date = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`
  const lines: string[] = []
  const vars = new Map<string, string>([[options.startSheet.id, 'sheet']])
  let counter = 1
  const relative = options.relative ?? null
  const varFor = (sheet: SheetRef): string => {
    let v = vars.get(sheet.id)
    if (!v) {
      v = `sheet${++counter}`
      vars.set(sheet.id, v)
      lines.push(`const ${v} = workbook.getWorksheet(${lit(sheet.name)})`)
    }
    return v
  }
  const range = (sheet: SheetRef, b: Bounds): string => {
    const v = varFor(sheet)
    if (relative && sheet.id === options.startSheet.id) {
      const dr = b.startRow - relative.row
      const dc = b.startColumn - relative.column
      const h = b.endRow - b.startRow
      const w = b.endColumn - b.startColumn
      let expr = dr || dc ? `origin.getOffsetRange(${dr}, ${dc})` : 'origin'
      if (h || w) expr += `.getResizedRange(${h}, ${w})`
      return expr
    }
    return `${v}.getRange(${lit(formatRange({ sheet: null, ...b }, false))})`
  }
  for (const step of steps) {
    switch (step.t) {
      case 'values': {
        const target = range(step.sheet, step.range)
        const single = step.rows.length === 1 && step.rows[0].length === 1
        const hasFormula = step.rows.some((row) => row.some((v) => typeof v === 'string' && v.startsWith('=')))
        if (single) {
          const v = step.rows[0][0]
          lines.push(typeof v === 'string' && v.startsWith('=') ? `await ${target}.setFormula(${lit(v)})` : `await ${target}.setValue(${lit(v === null ? '' : v)})`)
        } else lines.push(`await ${target}.${hasFormula ? 'setFormulas' : 'setValues'}(${rowsLiteral(step.rows)})`)
        break
      }
      case 'format':
        for (const b of step.ranges) lines.push(`await ${range(step.sheet, b)}.setFormat(${formatLiteral(step.format)})`)
        break
      case 'insertRows':
        lines.push(`await ${varFor(step.sheet)}.insertRows(${step.start + 1}${step.count === 1 ? '' : `, ${step.count}`})`)
        break
      case 'deleteRows':
        lines.push(`await ${varFor(step.sheet)}.deleteRows(${step.start + 1}${step.count === 1 ? '' : `, ${step.count}`})`)
        break
      case 'insertColumns':
        lines.push(`await ${varFor(step.sheet)}.insertColumns(${lit(columnLetters(step.start))}${step.count === 1 ? '' : `, ${step.count}`})`)
        break
      case 'deleteColumns':
        lines.push(`await ${varFor(step.sheet)}.deleteColumns(${lit(columnLetters(step.start))}${step.count === 1 ? '' : `, ${step.count}`})`)
        break
      case 'addSheet': {
        const v = `sheet${++counter}`
        vars.set(step.sheet.id, v)
        lines.push(`const ${v} = workbook.addWorksheet(${lit(step.sheet.name)})`)
        break
      }
      case 'deleteSheet':
        lines.push(`await ${varFor(step.sheet)}.delete()`)
        break
      case 'activateSheet':
        lines.push(`await ${varFor(step.sheet)}.activate()`)
        break
      case 'renameSheet':
        lines.push(`await ${varFor(step.sheet)}.setName(${lit(step.name)})`)
        break
      case 'sort':
        lines.push(`await ${range(step.sheet, step.range)}.sort([${step.keys.map((k) => `{ key: ${k.key}, ascending: ${k.ascending !== false} }`).join(', ')}]${step.hasHeader ? ', true' : ''})`)
        break
      case 'filter':
        lines.push(`await ${range(step.sheet, step.range)}.applyFilter()`)
        break
      case 'removeFilter':
        lines.push(`await ${varFor(step.sheet)}.removeFilter()`)
        break
      case 'clear':
        for (const b of step.ranges) lines.push(`await ${range(step.sheet, b)}.clear(${step.what === 'all' ? '' : lit(step.what)})`)
        break
      case 'merge':
      case 'unmerge':
        for (const b of step.ranges) lines.push(`await ${range(step.sheet, b)}.${step.t}()`)
        break
      case 'columnWidth':
        for (let c = step.start; c <= step.end; c++) lines.push(`await ${varFor(step.sheet)}.setColumnWidth(${lit(columnLetters(c))}, ${step.width})`)
        break
      case 'rowHeight':
        for (let r = step.start; r <= step.end; r++) lines.push(`await ${varFor(step.sheet)}.setRowHeight(${r + 1}, ${step.height})`)
        break
      case 'freeze':
        lines.push(`await ${varFor(step.sheet)}.freezePanes(${step.rows}, ${step.columns})`)
        break
      case 'tabColor':
        lines.push(`await ${varFor(step.sheet)}.setTabColor(${lit(step.color)})`)
        break
      case 'comment':
        lines.push(`// ${step.text}`)
        break
    }
  }
  const header = [
    '/**',
    ` * ${options.name}: recorded ${date}${relative ? ` with relative references (from ${cellAddress(relative.row, relative.column)})` : ''}.`,
    ' * @param {Workbook} workbook',
    ' */',
    'async function main(workbook) {',
    '  const sheet = workbook.getActiveWorksheet()',
  ]
  if (relative) header.push('  // Ranges on this sheet are offsets from the cell that is active when the macro runs.', '  const origin = workbook.getActiveCell()')
  const body = lines.length ? lines.map((line) => line.split('\n').map((l) => `  ${l}`).join('\n')) : ['  // Nothing was recorded.']
  return `${[...header, ...body, '}'].join('\n')}\n`
}
