/**
 * The workbook API scripts call, as carried out on the main thread.
 *
 * Scripts run in a sandboxed worker (src/scripts/sandbox.worker.ts) and talk to
 * this host in messages (src/scripts/protocol.ts): `bind` fixes what a handle
 * (sheet or range) refers to, `call` reads or writes. The script-facing
 * objects are built in the worker by src/scripts/client.ts; their typings for
 * the editor are in src/scripts/api-types.ts.
 *
 * Reading and writing reuse the AI assistant's helpers (src/ai/tools/
 * workbook.ts: A1 parsing, cells with spilled values, the used range), and
 * every write goes through Univer's facade and commands, so undo, the unsaved
 * mark and recalculation see ordinary edits. A run's writes are grouped into
 * one undo step by the runner (src/scripts/runner.ts), the same way the AI
 * groups an approved proposal.
 */
import type { FUniver, IStyleData } from '@univerjs/presets'
import type { FRange, FWorkbook, FWorksheet } from '@univerjs/sheets/facade'
import { columnIndex, formatRange, parseA1 } from '../ai/a1'
import { checksApi, plainResults } from '../checks/current'
import { getController as dataController } from '../data/current'
import { readCell, usedRange } from '../ai/tools/workbook'
import { settle } from '../ai/tools/write'
import { readSpills } from '../functions/spills'
import type { BindSpec, CellValue, FormatSpec, SortKey } from './protocol'

export class ScriptApiError extends Error {}

interface Bounds {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

type Handle =
  | { kind: 'sheet'; sheetId: string }
  | { kind: 'range'; sheetId: string; bounds: Bounds }
  | { kind: 'error'; message: string }

const MAX_CELLS = 2_000_000

const scalarOut = (value: CellValue | undefined): CellValue => (value === null || value === undefined ? '' : value)

function normaliseColour(value: unknown, what: string): string {
  if (typeof value !== 'string' || !/^#(?:[0-9a-fA-F]{3}|[0-9a-fA-F]{6})$/.test(value)) throw new ScriptApiError(`${what} must be a hex colour such as "#1f6feb".`)
  return value
}

/**
 * Carries out the operations of one script run against one workbook.
 * Handles (tokens) are local to the run.
 */
export class ScriptHost {
  private readonly handles = new Map<string, Handle>()
  /** Names of sheets added by this run, so a script can add then use them. */
  readonly log: string[] = []

  constructor(private readonly api: FUniver, private readonly unitId: string) {}

  private workbook(): FWorkbook {
    const workbook = this.api.getWorkbook(this.unitId)
    if (!workbook) throw new ScriptApiError('The workbook this script was running on is closed.')
    return workbook
  }

  private sheetById(id: string): FWorksheet {
    const sheet = this.workbook().getSheetBySheetId(id)
    if (!sheet) throw new ScriptApiError('That worksheet has been deleted.')
    return sheet
  }

  private sheetByName(name: string): FWorksheet {
    const sheets = this.workbook().getSheets()
    const sheet = sheets.find((s) => s.getSheetName() === name) ?? sheets.find((s) => s.getSheetName().toLowerCase() === name.toLowerCase())
    if (!sheet) throw new ScriptApiError(`There is no worksheet named "${name}". Worksheets: ${sheets.map((s) => s.getSheetName()).join(', ')}.`)
    return sheet
  }

  private handle(token: string | undefined): Handle {
    const handle = token ? this.handles.get(token) : undefined
    if (!handle) throw new ScriptApiError('Unknown worksheet or range.')
    if (handle.kind === 'error') throw new ScriptApiError(handle.message)
    return handle
  }

  private sheetOf(token: string | undefined): FWorksheet {
    const handle = this.handle(token)
    if (handle.kind === 'error') throw new ScriptApiError(handle.message)
    return this.sheetById(handle.sheetId)
  }

  private rangeOf(token: string | undefined): { sheet: FWorksheet; bounds: Bounds; fRange: FRange } {
    const handle = this.handle(token)
    if (handle.kind !== 'range') throw new ScriptApiError('Expected a range.')
    const sheet = this.sheetById(handle.sheetId)
    const b = handle.bounds
    const model = sheet.getSheet()
    if (b.endRow >= model.getRowCount() || b.endColumn >= model.getColumnCount()) throw new ScriptApiError(`${this.address(sheet, b)} is outside the worksheet.`)
    return { sheet, bounds: b, fRange: sheet.getRange(b.startRow, b.startColumn, b.endRow - b.startRow + 1, b.endColumn - b.startColumn + 1) }
  }

  private address(sheet: FWorksheet, b: Bounds): string {
    return formatRange({ sheet: sheet.getSheetName(), ...b })
  }

  private clampToSheet(sheet: FWorksheet, b: Bounds): Bounds {
    const model = sheet.getSheet()
    return { startRow: b.startRow, startColumn: b.startColumn, endRow: Math.min(b.endRow, model.getRowCount() - 1), endColumn: Math.min(b.endColumn, model.getColumnCount() - 1) }
  }

  // ------------------------------------------------------------------ bind

  bind(token: string, spec: BindSpec): void {
    try {
      this.handles.set(token, this.resolve(spec))
    } catch (error) {
      this.handles.set(token, { kind: 'error', message: error instanceof Error ? error.message : String(error) })
    }
  }

  private resolve(spec: BindSpec): Handle {
    switch (spec.kind) {
      case 'activeSheet': return { kind: 'sheet', sheetId: this.workbook().getActiveSheet().getSheetId() }
      case 'sheet': return { kind: 'sheet', sheetId: this.sheetByName(spec.name).getSheetId() }
      case 'sheetId': return { kind: 'sheet', sheetId: this.sheetById(spec.id).getSheetId() }
      case 'addSheet': {
        const workbook = this.workbook()
        const names = workbook.getSheets().map((s) => s.getSheetName().toLowerCase())
        let name = spec.name?.trim()
        if (name) {
          if (name.length > 31 || /[\\/?*[\]:]/.test(name)) throw new ScriptApiError('Worksheet names need 1-31 characters and none of \\ / ? * [ ] :')
          if (names.includes(name.toLowerCase())) throw new ScriptApiError(`A worksheet named "${name}" already exists.`)
        } else {
          let i = workbook.getSheets().length + 1
          while (names.includes(`sheet${i}`)) i++
          name = `Sheet${i}`
        }
        const active = workbook.getActiveSheet()
        const sheet = workbook.insertSheet(name)
        // Adding a sheet switches to it; Excel's addWorksheet does not.
        workbook.setActiveSheet(active)
        return { kind: 'sheet', sheetId: sheet.getSheetId() }
      }
      case 'selection': {
        const workbook = this.workbook()
        const sheet = workbook.getActiveSheet()
        const range = workbook.getActiveRange()?.getRange()
        const b = range ? { startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn } : { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }
        return { kind: 'range', sheetId: sheet.getSheetId(), bounds: b }
      }
      case 'range': {
        const sheet = this.sheetOf(spec.sheet)
        const parsed = parseA1(spec.address)
        if (!parsed) throw new ScriptApiError(`"${spec.address}" is not an A1 address such as "A1" or "B2:D10".`)
        const target = parsed.sheet ? this.sheetByName(parsed.sheet) : sheet
        return { kind: 'range', sheetId: target.getSheetId(), bounds: this.clampToSheet(target, parsed) }
      }
      case 'cell': {
        const parent = this.handle(spec.parent)
        const base = parent.kind === 'range' ? parent.bounds : { startRow: 0, startColumn: 0, endRow: 0, endColumn: 0 }
        if (parent.kind === 'error') throw new ScriptApiError(parent.message)
        if (!Number.isInteger(spec.row) || !Number.isInteger(spec.column) || spec.row + base.startRow < 0 || spec.column + base.startColumn < 0) throw new ScriptApiError('Row and column must be whole numbers inside the worksheet.')
        const row = base.startRow + spec.row
        const column = base.startColumn + spec.column
        return { kind: 'range', sheetId: parent.sheetId, bounds: { startRow: row, endRow: row, startColumn: column, endColumn: column } }
      }
      case 'usedRange': {
        const sheet = this.sheetOf(spec.sheet)
        const used = usedRange(this.api, sheet, this.unitId)
        return { kind: 'range', sheetId: sheet.getSheetId(), bounds: used ?? { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } }
      }
      case 'offset':
      case 'resize': {
        const parent = this.handle(spec.parent)
        if (parent.kind !== 'range') throw new ScriptApiError('Expected a range.')
        const b = parent.bounds
        const next = spec.kind === 'offset'
          ? { startRow: b.startRow + spec.rows, endRow: b.endRow + spec.rows, startColumn: b.startColumn + spec.columns, endColumn: b.endColumn + spec.columns }
          : { startRow: b.startRow, startColumn: b.startColumn, endRow: b.endRow + spec.rows, endColumn: b.endColumn + spec.columns }
        if (next.startRow < 0 || next.startColumn < 0 || next.endRow < next.startRow || next.endColumn < next.startColumn) throw new ScriptApiError('That range would start before row 1 or column A.')
        return { kind: 'range', sheetId: parent.sheetId, bounds: next }
      }
      case 'entireRow':
      case 'entireColumn': {
        const parent = this.handle(spec.parent)
        if (parent.kind !== 'range') throw new ScriptApiError('Expected a range.')
        const model = this.sheetById(parent.sheetId).getSheet()
        const b = parent.bounds
        return {
          kind: 'range',
          sheetId: parent.sheetId,
          bounds: spec.kind === 'entireRow'
            ? { startRow: b.startRow, endRow: b.endRow, startColumn: 0, endColumn: model.getColumnCount() - 1 }
            : { startRow: 0, endRow: model.getRowCount() - 1, startColumn: b.startColumn, endColumn: b.endColumn },
        }
      }
    }
  }

  // ------------------------------------------------------------------ calls

  /** Carries out one call. Throws ScriptApiError (or anything) for the script to see. */
  async call(op: string, target: string | undefined, args: unknown[]): Promise<unknown> {
    switch (op) {
      // Workbook
      case 'workbook.getName': return this.workbook().getName()
      case 'workbook.getWorksheets': return this.workbook().getSheets().map((s) => ({ id: s.getSheetId(), name: s.getSheetName() }))
      case 'workbook.hasWorksheet': return this.workbook().getSheets().some((s) => s.getSheetName().toLowerCase() === String(args[0] ?? '').toLowerCase())
      case 'workbook.getTestResults': {
        const checks = checksApi()
        if (!checks) return null
        return plainResults(checks.results(), (sheetId) => this.workbook().getSheetBySheetId(sheetId)?.getSheetName() ?? sheetId)
      }
      // Read-only: data tables, relationships and measures (Data > Relationships).
      case 'workbook.getDataModel': return dataController()?.model.describe(this.unitId) ?? { tables: [], relationships: [], measures: [] }
      case 'workbook.calculate': {
        await this.api.getFormula().executeCalculation?.()
        await settle(this.api, 10_000)
        return undefined
      }
      // Worksheet
      case 'sheet.getName': return this.sheetOf(target).getSheetName()
      case 'sheet.getId': return this.sheetOf(target).getSheetId()
      case 'sheet.getPosition': return this.workbook().getSheets().findIndex((s) => s.getSheetId() === this.sheetOf(target).getSheetId())
      case 'sheet.setName': {
        const name = String(args[0] ?? '').trim()
        if (!name || name.length > 31 || /[\\/?*[\]:]/.test(name)) throw new ScriptApiError('Worksheet names need 1-31 characters and none of \\ / ? * [ ] :')
        const sheet = this.sheetOf(target)
        if (this.workbook().getSheets().some((s) => s !== sheet && s.getSheetId() !== sheet.getSheetId() && s.getSheetName().toLowerCase() === name.toLowerCase())) throw new ScriptApiError(`A worksheet named "${name}" already exists.`)
        sheet.setName(name)
        return undefined
      }
      case 'sheet.activate': {
        this.workbook().setActiveSheet(this.sheetOf(target))
        return undefined
      }
      case 'sheet.delete': {
        const workbook = this.workbook()
        if (workbook.getSheets().length <= 1) throw new ScriptApiError('A workbook must keep at least one worksheet.')
        workbook.deleteSheet(this.sheetOf(target))
        return undefined
      }
      case 'sheet.insertRows':
      case 'sheet.deleteRows':
      case 'sheet.insertColumns':
      case 'sheet.deleteColumns': {
        const sheet = this.sheetOf(target)
        const rows = op.endsWith('Rows')
        const at = rows ? positiveInt(args[0], 'row') - 1 : columnArg(args[0])
        const count = args[1] === undefined ? 1 : positiveInt(args[1], 'count')
        const model = sheet.getSheet()
        const limit = rows ? model.getRowCount() : model.getColumnCount()
        if (at >= limit) throw new ScriptApiError('That is past the end of the worksheet.')
        if (op.startsWith('sheet.delete') && at + count > limit) throw new ScriptApiError('That deletes past the end of the worksheet.')
        if (op === 'sheet.insertRows') sheet.insertRowsBefore(at, count)
        else if (op === 'sheet.deleteRows') sheet.deleteRows(at, count)
        else if (op === 'sheet.insertColumns') sheet.insertColumnsBefore(at, count)
        else sheet.deleteColumns(at, count)
        return undefined
      }
      case 'sheet.freezePanes': {
        const sheet = this.sheetOf(target)
        const rows = Math.max(0, Number(args[0]) || 0)
        const columns = Math.max(0, Number(args[1]) || 0)
        if (!rows && !columns) sheet.cancelFreeze()
        else sheet.setFreeze({ xSplit: columns, ySplit: rows, startRow: rows, startColumn: columns })
        return undefined
      }
      case 'sheet.setColumnWidth': {
        this.sheetOf(target).setColumnWidth(columnArg(args[0]), positiveNumber(args[1], 'width'))
        return undefined
      }
      case 'sheet.setRowHeight': {
        this.sheetOf(target).setRowHeight(positiveInt(args[0], 'row') - 1, positiveNumber(args[1], 'height'))
        return undefined
      }
      case 'sheet.setTabColor': {
        this.sheetOf(target).setTabColor(normaliseColour(args[0], 'Tab colour'))
        return undefined
      }
      case 'sheet.removeFilter': {
        const filter = (this.sheetOf(target) as unknown as { getFilter?: () => { remove(): unknown } | null }).getFilter?.()
        filter?.remove()
        return undefined
      }
      // Range
      case 'range.getAddress': {
        const { sheet, bounds } = this.rangeOf(target)
        return this.address(sheet, bounds)
      }
      case 'range.getRowCount': { const { bounds } = this.rangeOf(target); return bounds.endRow - bounds.startRow + 1 }
      case 'range.getColumnCount': { const { bounds } = this.rangeOf(target); return bounds.endColumn - bounds.startColumn + 1 }
      case 'range.getRowIndex': return this.rangeOf(target).bounds.startRow
      case 'range.getColumnIndex': return this.rangeOf(target).bounds.startColumn
      case 'range.getValues': return this.read(target, 'value')
      case 'range.getFormulas': return this.read(target, 'formula')
      case 'range.getNumberFormats': return this.read(target, 'format')
      case 'range.getValue': return this.read(target, 'value', true)[0][0]
      case 'range.getFormula': return this.read(target, 'formula', true)[0][0]
      case 'range.getText': return this.read(target, 'text', true)[0][0]
      case 'range.getTexts': return this.read(target, 'text')
      case 'range.setValues':
      case 'range.setFormulas': return this.write(target, args[0], op === 'range.setFormulas')
      case 'range.setValue':
      case 'range.setFormula': {
        const { bounds } = this.rangeOf(target)
        const rows = bounds.endRow - bounds.startRow + 1
        const columns = bounds.endColumn - bounds.startColumn + 1
        return this.write(target, Array.from({ length: rows }, () => Array.from({ length: columns }, () => args[0])), op === 'range.setFormula')
      }
      case 'range.getFormat': return this.getFormat(target)
      case 'range.setFormat': return this.setFormat(target, (args[0] ?? {}) as FormatSpec)
      case 'range.clear': {
        const { fRange } = this.rangeOf(target)
        const what = args[0] ?? 'all'
        if (what === 'contents') fRange.clearContent()
        else if (what === 'formats') fRange.clearFormat()
        else fRange.clear()
        return undefined
      }
      case 'range.select': {
        const { sheet, fRange } = this.rangeOf(target)
        this.workbook().setActiveSheet(sheet)
        fRange.activate()
        return undefined
      }
      case 'range.merge': {
        this.rangeOf(target).fRange.merge()
        return undefined
      }
      case 'range.unmerge': {
        this.rangeOf(target).fRange.breakApart()
        return undefined
      }
      case 'range.sort': {
        const { fRange } = this.rangeOf(target)
        const keys = (Array.isArray(args[0]) ? args[0] : [{ key: 0, ascending: true }]) as SortKey[]
        const hasHeader = args[1] === true
        const { bounds, sheet } = this.rangeOf(target)
        const body = hasHeader ? sheet.getRange(bounds.startRow + 1, bounds.startColumn, bounds.endRow - bounds.startRow, bounds.endColumn - bounds.startColumn + 1) : fRange
        const sortable = body as unknown as { sort?: (spec: Array<{ column: number; ascending: boolean }>) => unknown }
        if (!sortable.sort) throw new ScriptApiError('Sorting is not available here.')
        sortable.sort(keys.map((k) => ({ column: bounds.startColumn + (Number(k.key) || 0), ascending: k.ascending !== false })))
        return undefined
      }
      case 'range.applyFilter': {
        const { fRange } = this.rangeOf(target)
        const filterable = fRange as unknown as { createFilter?: () => unknown; getFilter?: () => { remove(): unknown } | null }
        if (!filterable.createFilter) throw new ScriptApiError('Filters are not available here.')
        filterable.getFilter?.()?.remove()
        filterable.createFilter()
        return undefined
      }
      default:
        throw new ScriptApiError(`Unknown operation ${op}.`)
    }
  }

  private read(target: string | undefined, what: 'value' | 'formula' | 'format' | 'text', single = false): CellValue[][] {
    const { sheet, bounds } = this.rangeOf(target)
    const last = single ? { endRow: bounds.startRow, endColumn: bounds.startColumn } : bounds
    if ((last.endRow - bounds.startRow + 1) * (last.endColumn - bounds.startColumn + 1) > MAX_CELLS) throw new ScriptApiError(`At most ${MAX_CELLS.toLocaleString('en-US')} cells per call; read a smaller range.`)
    const spills = readSpills(this.api, this.unitId)[sheet.getSheetId()]
    const rows: CellValue[][] = []
    for (let row = bounds.startRow; row <= last.endRow; row++) {
      const out: CellValue[] = []
      for (let column = bounds.startColumn; column <= last.endColumn; column++) {
        const cell = readCell(sheet, row, column, spills)
        if (what === 'value') out.push(scalarOut(cell.value))
        else if (what === 'formula') out.push(cell.formula ?? scalarOut(cell.value))
        else if (what === 'format') out.push(cell.format ?? 'General')
        else out.push(cell.value === null ? '' : typeof cell.value === 'boolean' ? (cell.value ? 'TRUE' : 'FALSE') : String(cell.value))
      }
      rows.push(out)
    }
    return rows
  }

  private write(target: string | undefined, values: unknown, formulas: boolean): undefined {
    const { fRange, bounds, sheet } = this.rangeOf(target)
    if (!Array.isArray(values) || !values.length || values.some((row) => !Array.isArray(row))) throw new ScriptApiError(`${formulas ? 'setFormulas' : 'setValues'} needs rows of values, e.g. [[1, 2], [3, 4]].`)
    const rows = bounds.endRow - bounds.startRow + 1
    const columns = bounds.endColumn - bounds.startColumn + 1
    const width = Math.max(...(values as unknown[][]).map((row) => row.length))
    if (values.length !== rows || width !== columns || (values as unknown[][]).some((row) => row.length !== columns)) {
      throw new ScriptApiError(`The values are ${values.length}×${width} but ${this.address(sheet, bounds)} is ${rows}×${columns}.`)
    }
    if (rows * columns > MAX_CELLS) throw new ScriptApiError(`At most ${MAX_CELLS.toLocaleString('en-US')} cells per call.`)
    const cells = (values as unknown[][]).map((row) => row.map((value) => {
      if (value === null || value === undefined || value === '') return { v: null, f: null, si: null }
      if (typeof value === 'string' && value.startsWith('=') && value.length > 1) return { f: value, v: null, si: null }
      if (typeof value === 'number') {
        if (!Number.isFinite(value)) throw new ScriptApiError('Numbers must be finite (no NaN or Infinity).')
        return { v: value, f: null, si: null }
      }
      if (typeof value === 'boolean') return { v: value ? 1 : 0, t: 3, f: null, si: null }
      if (value instanceof Date) return { v: value.toISOString(), f: null, si: null }
      if (typeof value === 'string') return { v: value, f: null, si: null }
      throw new ScriptApiError(`Cells hold text, numbers and booleans, not ${typeof value}.`)
    }))
    fRange.setValues(cells as never)
    return undefined
  }

  private getFormat(target: string | undefined): Required<Omit<FormatSpec, 'fill'>> & { fill: string | null } {
    const { sheet, bounds } = this.rangeOf(target)
    const style: IStyleData = sheet.getSheet().getCellStyle(bounds.startRow, bounds.startColumn) ?? {}
    const ht = ({ 1: 'left', 2: 'center', 3: 'right' } as const)[style.ht as 1 | 2 | 3] ?? 'general'
    const vt = ({ 1: 'top', 2: 'middle', 3: 'bottom' } as const)[style.vt as 1 | 2 | 3] ?? 'bottom'
    return {
      bold: style.bl === 1,
      italic: style.it === 1,
      underline: style.ul?.s === 1,
      strikethrough: style.st?.s === 1,
      fontColor: style.cl?.rgb ?? '#000000',
      fill: style.bg?.rgb ?? null,
      fontSize: style.fs ?? 11,
      fontName: style.ff ?? 'Arial',
      numberFormat: style.n?.pattern || 'General',
      horizontalAlignment: ht,
      verticalAlignment: vt,
      wrapText: style.tb === 3,
    }
  }

  private setFormat(target: string | undefined, format: FormatSpec): undefined {
    const { fRange } = this.rangeOf(target)
    if (typeof format !== 'object' || format === null) throw new ScriptApiError('setFormat needs an object such as { bold: true, fill: "#ffff00" }.')
    const known = new Set(['bold', 'italic', 'underline', 'strikethrough', 'fontColor', 'fill', 'fontSize', 'fontName', 'numberFormat', 'horizontalAlignment', 'verticalAlignment', 'wrapText'])
    const unknown = Object.keys(format).filter((k) => !known.has(k))
    if (unknown.length) throw new ScriptApiError(`Unknown format ${unknown.map((k) => `"${k}"`).join(', ')}. Formats: ${[...known].join(', ')}.`)
    if (format.bold !== undefined) fRange.setFontWeight(format.bold ? 'bold' : 'normal')
    if (format.italic !== undefined) fRange.setFontStyle(format.italic ? 'italic' : 'normal')
    if (format.underline !== undefined) fRange.setFontLine(format.underline ? 'underline' : 'none')
    if (format.strikethrough !== undefined) fRange.setFontLine(format.strikethrough ? 'line-through' : 'none')
    if (format.fontColor !== undefined) fRange.setFontColor(normaliseColour(format.fontColor, 'fontColor'))
    if (format.fill !== undefined) {
      if (format.fill === null) fRange.setBackgroundColor(null as never)
      else fRange.setBackgroundColor(normaliseColour(format.fill, 'fill'))
    }
    if (format.fontSize !== undefined) fRange.setFontSize(positiveNumber(format.fontSize, 'fontSize'))
    if (format.fontName !== undefined) fRange.setFontFamily(String(format.fontName))
    if (format.horizontalAlignment !== undefined) {
      const map = { left: 'left', center: 'center', right: 'normal', general: 'normal' } as const
      const value = map[format.horizontalAlignment]
      if (!value) throw new ScriptApiError('horizontalAlignment is "general", "left", "center" or "right".')
      fRange.setHorizontalAlignment(value)
    }
    if (format.verticalAlignment !== undefined) {
      if (!['top', 'middle', 'bottom'].includes(format.verticalAlignment)) throw new ScriptApiError('verticalAlignment is "top", "middle" or "bottom".')
      fRange.setVerticalAlignment(format.verticalAlignment)
    }
    if (format.wrapText !== undefined) fRange.setWrap(Boolean(format.wrapText))
    if (format.numberFormat !== undefined) {
      const numfmt = fRange as unknown as { setNumberFormat?: (pattern: string) => unknown }
      if (!numfmt.setNumberFormat) throw new ScriptApiError('Number formats are not available here.')
      numfmt.setNumberFormat(String(format.numberFormat))
    }
    return undefined
  }
}

function positiveInt(value: unknown, what: string): number {
  if (typeof value !== 'number' || !Number.isInteger(value) || value < 1) throw new ScriptApiError(`${what} must be a whole number from 1.`)
  return value
}

function positiveNumber(value: unknown, what: string): number {
  if (typeof value !== 'number' || !Number.isFinite(value) || value <= 0) throw new ScriptApiError(`${what} must be a positive number.`)
  return value
}

/** A column as a letter ("C") or a 1-based number; returns the 0-based index. */
function columnArg(value: unknown): number {
  if (typeof value === 'string' && /^[A-Za-z]{1,3}$/.test(value.trim())) return columnIndex(value.trim())
  if (typeof value === 'number' && Number.isInteger(value) && value >= 1) return value - 1
  throw new ScriptApiError('A column is a letter such as "C" or a number from 1.')
}
