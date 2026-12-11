/**
 * The macro recorder: listens to Univer's command service while recording and
 * turns the user's commands into steps for src/scripts/macro-code.ts.
 *
 * Only top-level user commands are recorded. Univer's ribbon buttons are
 * wrappers (Bold -> set-range-bold -> set-style); the recorder translates the
 * innermost command it knows (set-style, insert-row, remove-row-by-range…),
 * which carries the full parameters, and skips commands nested inside one it
 * already recorded. A top-level command nothing inside could be translated
 * becomes `// not recorded: <command id>`.
 *
 * What a step writes is read back from the sheet after the command ran (the
 * values in the edited range, the resulting style), so a toggle such as Bold
 * is recorded as the state it produced.
 */
import type { ICommandInfo, IDisposable, Injector, IStyleData } from '@univerjs/presets'
import { CommandType, ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { SheetsSelectionsService } from '@univerjs/sheets'
import type { Workbook } from '@univerjs/presets'
import { generateMacro, type Bounds, type MacroStep, type SheetRef } from './macro-code'
import type { CellValue, FormatSpec } from './protocol'

/** Commands that change nothing in the workbook (views, selection, clipboard reads, panels). */
const IGNORED = /(^|\.)(operation|set-selections|select-|scroll|zoom|copy$|copy\b|move-selection|expand-selection|select-all|set-zoom|undo|redo|open|close|toggle-gridlines|change-zoom|format-painter|set-once|set-infinite|sidebar|dialog|show|focus|editor|hover|cursor|activate-|selection)/i
const IGNORED_IDS = new Set(['univer.command.copy', 'sheet.command.copy', 'scripts.record-macro', 'scripts.stop-recording', 'scripts.open-editor', 'doc.command.insert-text', 'doc.command.delete-text', 'doc.command.update-text', 'doc.command.ime-input'])

const KNOWN = new Set([
  'sheet.command.set-range-values',
  'sheet.command.set-style',
  'sheet.command.numfmt.set.numfmt',
  'sheet.command.insert-row',
  'sheet.command.insert-col',
  'sheet.command.remove-row-by-range',
  'sheet.command.remove-col-by-range',
  'sheet.command.insert-sheet',
  'sheet.command.remove-sheet',
  'sheet.command.set-worksheet-name',
  'sheet.command.set-worksheet-activate',
  'sheet.command.sort-range',
  'sheet.command.set-filter-range',
  'sheet.command.remove-sheet-filter',
  'sheet.command.clear-selection-content',
  'sheet.command.clear-selection-format',
  'sheet.command.clear-selection-all',
  'sheet.command.add-worksheet-merge',
  'sheet.command.add-worksheet-merge-all',
  'sheet.command.remove-worksheet-merge',
  'sheet.command.set-worksheet-col-width',
  'sheet.command.set-worksheet-row-height',
  'sheet.command.set-frozen',
  'sheet.command.cancel-frozen',
  'sheet.command.set-tab-color',
])

const STYLE_KEYS: Record<string, keyof FormatSpec> = {
  bl: 'bold', it: 'italic', ul: 'underline', st: 'strikethrough', cl: 'fontColor', bg: 'fill', fs: 'fontSize', ff: 'fontName', ht: 'horizontalAlignment', vt: 'verticalAlignment', tb: 'wrapText', n: 'numberFormat',
}

function formatValue(key: keyof FormatSpec, style: IStyleData): FormatSpec[keyof FormatSpec] {
  switch (key) {
    case 'bold': return style.bl === 1
    case 'italic': return style.it === 1
    case 'underline': return style.ul?.s === 1
    case 'strikethrough': return style.st?.s === 1
    case 'fontColor': return style.cl?.rgb ?? '#000000'
    case 'fill': return style.bg?.rgb ?? null
    case 'fontSize': return style.fs ?? 11
    case 'fontName': return style.ff ?? 'Arial'
    case 'horizontalAlignment': return ({ 1: 'left', 2: 'center', 3: 'right' } as const)[style.ht as 1 | 2 | 3] ?? 'general'
    case 'verticalAlignment': return ({ 1: 'top', 2: 'middle', 3: 'bottom' } as const)[style.vt as 1 | 2 | 3] ?? 'bottom'
    case 'wrapText': return style.tb === 3
    case 'numberFormat': return style.n?.pattern || 'General'
  }
}

interface Before {
  unitId: string
  sheetId: string
  sheets: Map<string, string>
  selection: Bounds[]
}

interface Frame {
  info: ICommandInfo
  known: boolean
  /** A known command inside a recorded one. */
  nested: boolean
  /** An unknown top-level command: whether something inside it was recorded. */
  wrapper: boolean
  recordedInside: boolean
  before: Before | null
}

export interface RecorderOptions {
  /** "Use relative references". */
  relative?: boolean
}

export class MacroRecorder {
  private readonly commands: ICommandService
  private readonly instances: IUniverInstanceService
  private readonly disposables: IDisposable[] = []
  private readonly stack: Frame[] = []
  private readonly frames = new WeakMap<ICommandInfo, Frame>()
  private steps: MacroStep[] = []
  private start: { unitId: string; sheet: SheetRef; relative: { row: number; column: number } | null } | null = null
  private listeners = new Set<() => void>()

  constructor(private readonly injector: Injector) {
    this.commands = injector.get(ICommandService)
    this.instances = injector.get(IUniverInstanceService)
  }

  get recording(): boolean {
    return this.start !== null
  }

  get stepCount(): number {
    return this.steps.length
  }

  subscribe(listener: () => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(): void {
    for (const l of [...this.listeners]) l()
  }

  begin(options: RecorderOptions = {}): boolean {
    if (this.start) return false
    const workbook = this.workbook()
    if (!workbook) return false
    const sheet = workbook.getActiveSheet()
    const selection = this.selection()
    this.start = {
      unitId: workbook.getUnitId(),
      sheet: { id: sheet.getSheetId(), name: sheet.getName() },
      relative: options.relative ? { row: selection[0]?.startRow ?? 0, column: selection[0]?.startColumn ?? 0 } : null,
    }
    this.steps = []
    this.disposables.push(
      this.commands.beforeCommandExecuted((info) => this.before(info)),
      this.commands.onCommandExecuted((info) => this.after(info)),
    )
    this.emit()
    return true
  }

  /** Stops recording and returns the script, or null when not recording. */
  end(name: string): string | null {
    if (!this.start) return null
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.stack.length = 0
    const code = generateMacro(this.steps, { name, startSheet: this.start.sheet, relative: this.start.relative })
    this.start = null
    this.steps = []
    this.emit()
    return code
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.start = null
    this.listeners.clear()
  }

  // ------------------------------------------------------------------ listening

  private workbook(): Workbook | null {
    return this.instances.getCurrentUnitOfType<Workbook>(UniverInstanceType.UNIVER_SHEET) ?? null
  }

  private selection(): Bounds[] {
    try {
      const selections = this.injector.get(SheetsSelectionsService).getCurrentSelections() ?? []
      return selections.map((s) => ({ startRow: s.range.startRow, endRow: s.range.endRow, startColumn: s.range.startColumn, endColumn: s.range.endColumn }))
    } catch {
      return []
    }
  }

  private snapshot(): Before | null {
    const workbook = this.workbook()
    if (!workbook) return null
    return {
      unitId: workbook.getUnitId(),
      sheetId: workbook.getActiveSheet().getSheetId(),
      sheets: new Map(workbook.getSheets().map((s) => [s.getSheetId(), s.getName()])),
      selection: this.selection(),
    }
  }

  private executingLevel(): number {
    return (this.commands as unknown as { _commandExecutingLevel?: number })._commandExecutingLevel ?? 0
  }

  private before(info: ICommandInfo): void {
    if (info.type !== CommandType.COMMAND) return
    const known = KNOWN.has(info.id)
    const insideRecorded = this.stack.some((f) => f.known && !f.nested)
    const topLevel = this.stack.length === 0 && this.executingLevel() === 0
    if (!known && !topLevel) return
    if (!known && (IGNORED_IDS.has(info.id) || IGNORED.test(info.id))) return
    const frame: Frame = { info, known, nested: known && insideRecorded, wrapper: !known, recordedInside: false, before: this.snapshot() }
    this.frames.set(info, frame)
    this.stack.push(frame)
  }

  private after(info: ICommandInfo): void {
    const frame = this.frames.get(info)
    if (!frame) return
    const index = this.stack.lastIndexOf(frame)
    if (index >= 0) this.stack.splice(index, 1)
    if (frame.known && !frame.nested) {
      const before = frame.before
      if (before && before.unitId === this.start?.unitId) {
        const steps = this.translate(info, before)
        if (steps.length) {
          this.steps.push(...steps)
          for (const f of this.stack) f.recordedInside = true
          this.emit()
        }
      }
    } else if (frame.wrapper && !frame.recordedInside) {
      this.steps.push({ t: 'comment', text: `not recorded: ${info.id}` })
      this.emit()
    }
  }

  // ------------------------------------------------------------------ translation

  private sheetRef(before: Before, sheetId: string | undefined): SheetRef {
    const id = sheetId ?? before.sheetId
    const live = this.workbook()?.getSheetBySheetId(id)?.getName()
    return { id, name: before.sheets.get(id) ?? live ?? id }
  }

  private cellOut(sheetId: string, row: number, column: number): CellValue {
    const sheet = this.workbook()?.getSheetBySheetId(sheetId)
    const cell = sheet?.getCellRaw(row, column)
    if (!cell) return null
    if (cell.f) return cell.f
    if (cell.si) {
      const formula = sheet?.getCell(row, column)?.f
      if (formula) return formula
    }
    let v = cell.v
    if ((v === undefined || v === null || v === '') && cell.p) v = (cell.p as { body?: { dataStream?: string } }).body?.dataStream?.replace(/\r?\n$/, '') ?? ''
    if (v === undefined || v === null || v === '') return null
    if (cell.t === 3) return v === 1 || v === true || v === 'TRUE'
    return v as CellValue
  }

  private translate(info: ICommandInfo, before: Before): MacroStep[] {
    const params = (info.params ?? {}) as Record<string, unknown>
    const sheetId = (params.subUnitId as string | undefined) ?? before.sheetId
    const sheet = this.sheetRef(before, sheetId)
    const range = params.range as Bounds | undefined
    const ranges = (range ? [range] : before.selection).map((b) => ({ startRow: b.startRow, endRow: b.endRow, startColumn: b.startColumn, endColumn: b.endColumn }))
    switch (info.id) {
      case 'sheet.command.set-range-values': {
        let targets = ranges
        const value = params.value as Record<string, unknown> | undefined
        if (!range && value && !Array.isArray(value) && !('v' in value || 'f' in value || 'p' in value || 's' in value || 'si' in value)) {
          // A matrix keyed by absolute row and column.
          const rows = Object.keys(value).map(Number)
          const columns = rows.flatMap((r) => Object.keys((value[r] as object) ?? {}).map(Number))
          if (!rows.length || !columns.length) return []
          targets = [{ startRow: Math.min(...rows), endRow: Math.max(...rows), startColumn: Math.min(...columns), endColumn: Math.max(...columns) }]
        }
        return targets.map((b) => {
          const rows: CellValue[][] = []
          for (let r = b.startRow; r <= b.endRow; r++) {
            const row: CellValue[] = []
            for (let c = b.startColumn; c <= b.endColumn; c++) row.push(this.cellOut(sheetId, r, c))
            rows.push(row)
          }
          return { t: 'values', sheet, range: b, rows } satisfies MacroStep
        })
      }
      case 'sheet.command.set-style': {
        const style = params.style as { type?: string } | undefined
        const key = style?.type ? STYLE_KEYS[style.type] : undefined
        if (!key) return [{ t: 'comment', text: `not recorded: ${info.id} (${style?.type ?? 'style'})` }]
        const live = this.workbook()?.getSheetBySheetId(sheetId)
        return ranges.map((b) => ({ t: 'format', sheet, ranges: [b], format: { [key]: formatValue(key, live?.getComposedCellStyle?.(b.startRow, b.startColumn) ?? live?.getCellStyle?.(b.startRow, b.startColumn) ?? {}) } }) satisfies MacroStep)
      }
      case 'sheet.command.numfmt.set.numfmt': {
        const values = (params.values as Array<{ row: number; col: number; pattern?: string }> | undefined) ?? []
        const byPattern = new Map<string, Array<{ row: number; col: number }>>()
        for (const v of values) {
          const pattern = v.pattern || 'General'
          if (!byPattern.has(pattern)) byPattern.set(pattern, [])
          byPattern.get(pattern)!.push(v)
        }
        const steps: MacroStep[] = []
        for (const [pattern, cells] of byPattern) {
          const box = { startRow: Math.min(...cells.map((c) => c.row)), endRow: Math.max(...cells.map((c) => c.row)), startColumn: Math.min(...cells.map((c) => c.col)), endColumn: Math.max(...cells.map((c) => c.col)) }
          const area = (box.endRow - box.startRow + 1) * (box.endColumn - box.startColumn + 1)
          const boxes = area === cells.length ? [box] : cells.map((c) => ({ startRow: c.row, endRow: c.row, startColumn: c.col, endColumn: c.col }))
          steps.push({ t: 'format', sheet, ranges: boxes, format: { numberFormat: pattern } })
        }
        return steps
      }
      case 'sheet.command.insert-row':
      case 'sheet.command.insert-col': {
        if (!range) return []
        const rows = info.id.endsWith('row')
        return [{ t: rows ? 'insertRows' : 'insertColumns', sheet, start: rows ? range.startRow : range.startColumn, count: rows ? range.endRow - range.startRow + 1 : range.endColumn - range.startColumn + 1 }]
      }
      case 'sheet.command.remove-row-by-range':
      case 'sheet.command.remove-col-by-range': {
        if (!range) return []
        const rows = info.id.includes('-row-')
        return [{ t: rows ? 'deleteRows' : 'deleteColumns', sheet, start: rows ? range.startRow : range.startColumn, count: rows ? range.endRow - range.startRow + 1 : range.endColumn - range.startColumn + 1 }]
      }
      case 'sheet.command.insert-sheet': {
        const workbook = this.workbook()
        const added = workbook?.getSheets().find((s) => !before.sheets.has(s.getSheetId()))
        if (!added) return []
        return [{ t: 'addSheet', sheet: { id: added.getSheetId(), name: added.getName() } }]
      }
      case 'sheet.command.remove-sheet':
        return [{ t: 'deleteSheet', sheet }]
      case 'sheet.command.set-worksheet-name':
        return typeof params.name === 'string' ? [{ t: 'renameSheet', sheet, name: params.name }] : []
      case 'sheet.command.set-worksheet-activate':
        return [{ t: 'activateSheet', sheet }]
      case 'sheet.command.sort-range': {
        if (!range) return []
        const rules = (params.orderRules as Array<{ colIndex: number; type: string }> | undefined) ?? []
        const hasHeader = params.hasTitle === true
        return [{ t: 'sort', sheet, range: ranges[0], hasHeader, keys: rules.map((r) => ({ key: r.colIndex - range.startColumn, ascending: r.type !== 'desc' })) }]
      }
      case 'sheet.command.set-filter-range':
        return range ? [{ t: 'filter', sheet, range: ranges[0] }] : []
      case 'sheet.command.remove-sheet-filter':
        return [{ t: 'removeFilter', sheet }]
      case 'sheet.command.clear-selection-content':
      case 'sheet.command.clear-selection-format':
      case 'sheet.command.clear-selection-all':
        return [{ t: 'clear', sheet, ranges, what: info.id.endsWith('content') ? 'contents' : info.id.endsWith('format') ? 'formats' : 'all' }]
      case 'sheet.command.add-worksheet-merge':
      case 'sheet.command.add-worksheet-merge-all':
        return [{ t: 'merge', sheet, ranges: ((params.selections as Bounds[] | undefined) ?? ranges) }]
      case 'sheet.command.remove-worksheet-merge':
        return [{ t: 'unmerge', sheet, ranges: ((params.ranges as Bounds[] | undefined) ?? ranges) }]
      case 'sheet.command.set-worksheet-col-width':
      case 'sheet.command.set-worksheet-row-height': {
        const value = Number(params.value)
        const targets = (params.ranges as Bounds[] | undefined)?.length ? (params.ranges as Bounds[]) : ranges
        const columns = info.id.endsWith('col-width')
        return targets.map((b) => (columns
          ? { t: 'columnWidth', sheet, start: b.startColumn, end: b.endColumn, width: value }
          : { t: 'rowHeight', sheet, start: b.startRow, end: b.endRow, height: value }) as MacroStep)
      }
      case 'sheet.command.set-frozen':
        return [{ t: 'freeze', sheet, rows: Number(params.ySplit ?? params.startRow ?? 0), columns: Number(params.xSplit ?? params.startColumn ?? 0) }]
      case 'sheet.command.cancel-frozen':
        return [{ t: 'freeze', sheet, rows: 0, columns: 0 }]
      case 'sheet.command.set-tab-color':
        return typeof params.value === 'string' ? [{ t: 'tabColor', sheet, color: params.value }] : []
      default:
        return []
    }
  }
}
