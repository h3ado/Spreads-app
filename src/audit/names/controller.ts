/**
 * Defined names on the UI thread: what the Name Manager lists, creating,
 * editing and deleting through Univer's own (undoable) commands, Create from
 * Selection, Apply Names, and Use in Formula.
 *
 * Univer stores names and its formula engine resolves them, including names
 * that refer to formulas and to LAMBDAs (`=MyFn(5)`); its own side panel
 * covers add, edit and delete. This adds what Excel's manager has on top: the
 * live value of each name, scope and error filters, table names in the same
 * list, and the three commands around it.
 */
import { IEditorService, InsertDefinedNameCommand, RemoveDefinedNameCommand, SetDefinedNameCommand, SetRangeValuesCommand } from '@univerjs/preset-sheets-core'
import type { ICellData, IDisposable } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { IDefinedNamesService, IFunctionService } from '@univerjs/engine-formula'
import type { BehaviorSubject } from 'rxjs'
import type { DialogHost } from '../dialogs'
import type { AuditEngine, EvalValue } from '../engine'
import { formatValue } from '../evaluate/stepper'
import { activeCell, type Engine, formulaOf, injectorOf, notify, rawCell, selectedRanges, sheetName, sheetsOf, workbookOf } from '../sheet'
import { Signal } from '../ui/common'
import {
  absoluteRef, applyNames, type CreateOptions, type ExistingName, guessLabelEdges, type NamedRange, namesFromSelection, rangeOfRefersTo, validateName, WORKBOOK_SCOPE,
} from './logic'

export interface NameRow {
  id: string
  name: string
  kind: 'name' | 'table'
  /** As stored: `Sheet1!$A$1:$A$9`, `=LAMBDA(x,x*2)`, `=0.2`. */
  refersTo: string
  /** Sheet id, or WORKBOOK_SCOPE. */
  scope: string
  scopeLabel: string
  comment: string
  /** The live value as text: a number, `{1;2;3}`, `LAMBDA(…)`, `#REF!`. Empty until evaluated. */
  value: string
  isError: boolean
}

export interface NameInput {
  id?: string
  name: string
  refersTo: string
  scope: string
  comment: string
}

interface StoredName {
  id: string
  name: string
  formulaOrRefString: string
  comment?: string
  localSheetId?: string
  hidden?: boolean
}

export type NameFilter = 'all' | 'workbook' | 'sheet' | 'errors' | 'names' | 'tables'

/** Cells whose formulas Apply Names rewrites at most in one go. */
const APPLY_LIMIT = 20_000

export class NamesController {
  readonly changed = new Signal()
  private readonly disposables: IDisposable[] = []
  private values = new Map<string, { text: string; isError: boolean }>()
  private evaluating = 0
  /** The name the edit dialog is open on; null for a new one. */
  editing: NameInput | null = null

  constructor(
    private readonly engine: Engine,
    private readonly audit: AuditEngine,
    private readonly dialogs: DialogHost,
    private readonly menuNames: BehaviorSubject<Array<{ label: string; value: string }>>,
  ) {
    const api = engine.univerAPI
    const refresh = () => {
      this.publishMenu()
      if (this.dialogs.isOpen('name-manager')) void this.evaluateAll()
      this.changed.emit()
    }
    this.disposables.push(
      api.addEvent(api.Event.CommandExecuted, (command) => {
        if (command.type === CommandType.MUTATION && /defined-name|table|set-worksheet-name|insert-sheet|remove-sheet/.test(command.id)) refresh()
      }),
      api.addEvent(api.Event.WorkbookCreated, refresh),
      api.addEvent(api.Event.WorkbookDisposed, () => {
        this.values.clear()
        this.menuNames.next([])
      }),
      // Values of names follow the cells they refer to.
      api.getFormula().calculationEnd(() => {
        if (this.dialogs.isOpen('name-manager')) void this.evaluateAll()
      }),
    )
    this.publishMenu()
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
  }

  private unitId(): string | null {
    return this.engine.univerAPI.getActiveWorkbook()?.getId() ?? null
  }

  private stored(): StoredName[] {
    const unitId = this.unitId()
    if (!unitId) return []
    return Object.values((injectorOf(this.engine).get(IDefinedNamesService).getDefinedNameMap(unitId) ?? {}) as Record<string, StoredName>).filter((item) => !item.hidden)
  }

  private publishMenu(): void {
    this.menuNames.next(this.stored().map((item) => item.name).sort((a, b) => a.localeCompare(b)).map((name) => ({ label: name, value: name })))
  }

  // --------------------------------------------------------------------- list

  rows(filter: NameFilter = 'all'): NameRow[] {
    const here = this.engine.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId()
    const names: NameRow[] = this.stored().map((item) => {
      const scope = item.localSheetId && item.localSheetId !== WORKBOOK_SCOPE ? item.localSheetId : WORKBOOK_SCOPE
      const value = this.values.get(item.id)
      return {
        id: item.id,
        name: item.name,
        kind: 'name',
        refersTo: item.formulaOrRefString.startsWith('=') ? item.formulaOrRefString : `=${item.formulaOrRefString}`,
        scope,
        scopeLabel: scope === WORKBOOK_SCOPE ? 'Workbook' : sheetName(this.engine, scope) || '(deleted sheet)',
        comment: item.comment ?? '',
        value: value?.text ?? '',
        isError: value?.isError ?? false,
      }
    })
    const fWorkbook = this.engine.univerAPI.getActiveWorkbook() as unknown as { getTableList?: () => Array<{ id: string; name: string; subUnitId: string; range: { startRow: number; endRow: number; startColumn: number; endColumn: number } }> } | null
    const tables: NameRow[] = (fWorkbook?.getTableList?.() ?? []).map((table) => ({
      id: `table:${table.id}`,
      name: table.name,
      kind: 'table',
      refersTo: `=${absoluteRef(sheetName(this.engine, table.subUnitId), table.range)}`,
      scope: WORKBOOK_SCOPE,
      scopeLabel: 'Workbook',
      comment: '',
      value: this.values.get(`table:${table.id}`)?.text ?? '',
      isError: false,
    }))
    const all = [...names, ...tables].sort((a, b) => a.name.localeCompare(b.name))
    switch (filter) {
      case 'workbook': return all.filter((row) => row.scope === WORKBOOK_SCOPE)
      case 'sheet': return all.filter((row) => row.scope === here)
      case 'errors': return all.filter((row) => row.isError)
      case 'names': return all.filter((row) => row.kind === 'name')
      case 'tables': return all.filter((row) => row.kind === 'table')
      default: return all
    }
  }

  /** Asks the engine for the current value of every name. */
  async evaluateAll(): Promise<void> {
    const unitId = this.unitId()
    const active = activeCell(this.engine)
    if (!unitId || !active) return
    const run = ++this.evaluating
    const rows = this.rows()
    const values = new Map<string, { text: string; isError: boolean }>()
    // A sheet-scoped name is evaluated on its sheet; everything else where the user is.
    const groups = new Map<string, NameRow[]>()
    for (const row of rows) {
      const sheetId = row.scope === WORKBOOK_SCOPE ? active.sheetId : row.scope
      groups.set(sheetId, [...(groups.get(sheetId) ?? []), row])
    }
    for (const [sheetId, group] of groups) {
      let results: EvalValue[]
      try {
        results = await this.audit.evaluate({
          unitId,
          cell: { sheetId, row: sheetId === active.sheetId ? active.row : 0, column: sheetId === active.sheetId ? active.column : 0 },
          expressions: group.map((row) => row.refersTo.slice(1)),
        })
      } catch {
        results = []
      }
      group.forEach((row, i) => {
        const value = results[i]
        if (!value) return
        const first = value.type === 'array' ? value.items[0] : value
        const isError = value.type === 'error' || (value.type === 'array' && value.items.some((item) => item.type === 'error')) || (first?.type === 'error')
        values.set(row.id, { text: value.type === 'empty' ? '' : formatValue(value), isError })
      })
    }
    if (run !== this.evaluating) return
    this.values = values
    this.changed.emit()
  }

  // ------------------------------------------------------------------ editing

  private existing(): ExistingName[] {
    return this.rows().map((row) => ({ id: row.id, name: row.name, scope: row.scope }))
  }

  /** Why the input cannot be saved, or null. */
  problem(input: NameInput): string | null {
    const functions = injectorOf(this.engine).get(IFunctionService)
    const isFunction = (name: string) => functions.hasExecutor(name.toUpperCase() as never)
    const invalid = validateName(input.name.trim(), this.existing(), input.scope, { selfId: input.id, isFunction })
    if (invalid) return invalid
    // A table and a name cannot share a name whatever their scope: formulas could not tell them apart.
    if (this.rows('tables').some((table) => table.name.toLowerCase() === input.name.trim().toLowerCase())) return 'A table already has that name.'
    if (!input.refersTo.trim() || input.refersTo.trim() === '=') return 'Enter what the name refers to: a range, a constant or a formula.'
    return null
  }

  /** Creates or updates a name. Throws an Error with a readable message when the input is not valid. */
  save(input: NameInput): string {
    const unitId = this.unitId()
    if (!unitId) throw new Error('No workbook is open.')
    const problem = this.problem(input)
    if (problem) throw new Error(problem)
    const refersTo = input.refersTo.trim()
    // A plain reference is stored the way Univer writes it (no `=`); anything else is a formula.
    const plain = rangeOfRefersTo(refersTo)
    const id = input.id ?? `name-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`
    const params = {
      unitId,
      id,
      name: input.name.trim(),
      formulaOrRefString: plain ? refersTo.replace(/^=/, '') : refersTo.startsWith('=') ? refersTo : `=${refersTo}`,
      comment: input.comment.trim() || undefined,
      localSheetId: input.scope,
      hidden: false,
    }
    const commands = injectorOf(this.engine).get(ICommandService)
    const before = input.id ? this.stored().find((item) => item.id === input.id) : undefined
    const ok = before
      ? commands.syncExecuteCommand(SetDefinedNameCommand.id, params)
      : commands.syncExecuteCommand(InsertDefinedNameCommand.id, params)
    if (!ok) throw new Error('The name could not be saved.')
    return id
  }

  remove(ids: string[]): number {
    const unitId = this.unitId()
    if (!unitId) return 0
    const commands = injectorOf(this.engine).get(ICommandService)
    let removed = 0
    for (const item of this.stored()) {
      if (ids.includes(item.id) && commands.syncExecuteCommand(RemoveDefinedNameCommand.id, { ...item, unitId })) removed++
    }
    return removed
  }

  // ------------------------------------------------------------------ dialogs

  openManager(): void {
    this.dialogs.open('name-manager')
    void this.evaluateAll()
  }

  /** Opens the editor on an existing name, or on a new one proposed from the selection. */
  openEdit(id?: string): void {
    const row = id ? this.rows().find((item) => item.id === id && item.kind === 'name') : undefined
    if (row) this.editing = { id: row.id, name: row.name, refersTo: row.refersTo, scope: row.scope, comment: row.comment }
    else {
      const selection = selectedRanges(this.engine)[0]
      const refersTo = selection ? `=${absoluteRef(sheetName(this.engine, selection.sheetId), selection)}` : '='
      this.editing = { name: '', refersTo, scope: WORKBOOK_SCOPE, comment: '' }
    }
    this.dialogs.close('name-edit')
    this.dialogs.open('name-edit', row ? 'Edit Name' : 'New Name')
  }

  scopes(): Array<{ id: string; label: string }> {
    return [{ id: WORKBOOK_SCOPE, label: 'Workbook' }, ...sheetsOf(this.engine).map((sheet) => ({ id: sheet.id, label: sheet.name }))]
  }

  openCreate(): void {
    if (!selectedRanges(this.engine).length) return
    this.dialogs.open('create-names')
  }

  openApply(): void {
    if (!this.namedRanges().length) {
      notify(this.engine, 'There are no names that refer to a range in this workbook.', 'info')
      return
    }
    this.dialogs.open('apply-names')
  }

  // --------------------------------------------------- create from selection

  private reader(sheetId: string): (row: number, column: number) => unknown {
    return (row, column) => (rawCell(this.engine, { sheetId, row, column }) as ICellData | null | undefined)?.v ?? null
  }

  guessEdges(): CreateOptions {
    const selection = selectedRanges(this.engine)[0]
    return selection ? guessLabelEdges(this.reader(selection.sheetId), selection) : {}
  }

  /**
   * Creates a workbook name for each label along the chosen edges of the selection.
   * A label whose name already exists replaces that name's range, as Excel does after asking.
   */
  createFromSelection(options: CreateOptions): { created: string[]; replaced: string[]; skipped: string[] } {
    const selection = selectedRanges(this.engine)[0]
    const result = { created: [] as string[], replaced: [] as string[], skipped: [] as string[] }
    if (!selection) return result
    const sheet = sheetName(this.engine, selection.sheetId)
    for (const { name, range } of namesFromSelection(this.reader(selection.sheetId), selection, options)) {
      const existing = this.rows().find((row) => row.scope === WORKBOOK_SCOPE && row.name.toLowerCase() === name.toLowerCase())
      const input: NameInput = { id: existing?.kind === 'name' ? existing.id : undefined, name, refersTo: `=${absoluteRef(sheet, range)}`, scope: WORKBOOK_SCOPE, comment: existing?.comment ?? '' }
      try {
        if (existing?.kind === 'table') throw new Error('table')
        this.save(input)
        ;(existing ? result.replaced : result.created).push(name)
      } catch {
        result.skipped.push(name)
      }
    }
    return result
  }

  // -------------------------------------------------------------- apply names

  /** Names that refer to one plain range, with the sheet that range is on. */
  namedRanges(): NamedRange[] {
    const workbook = workbookOf(this.engine)
    return this.rows('names').flatMap((row): NamedRange[] => {
      const target = rangeOfRefersTo(row.refersTo)
      if (!target) return []
      const sheet = target.sheet ?? (row.scope !== WORKBOOK_SCOPE ? workbook?.getSheetBySheetId(row.scope)?.getName() : undefined)
      return sheet ? [{ name: row.name, sheet, range: target.range }] : []
    })
  }

  /**
   * Replaces references by the chosen names in the formulas of the selection (one undo step).
   * A single selected cell means the whole sheet, as in Excel.
   */
  applyNames(chosen: string[]): { cells: number; replaced: number } {
    const fWorkbook = this.engine.univerAPI.getActiveWorkbook()
    const fSheet = fWorkbook?.getActiveSheet()
    const result = { cells: 0, replaced: 0 }
    if (!fWorkbook || !fSheet) return result
    const sheetId = fSheet.getSheetId()
    const wanted = new Set(chosen.map((name) => name.toLowerCase()))
    const names = this.namedRanges().filter((item) => wanted.has(item.name.toLowerCase()))
    if (!names.length) return result
    let ranges = selectedRanges(this.engine)
    const single = ranges.length === 1 && ranges[0].startRow === ranges[0].endRow && ranges[0].startColumn === ranges[0].endColumn
    const used = fSheet.getSheet().getCellMatrix().getDataRange()
    if (single || !ranges.length) ranges = [{ sheetId, startRow: 0, endRow: used.endRow, startColumn: 0, endColumn: used.endColumn }]
    const cellValue: Record<number, Record<number, ICellData>> = {}
    let visited = 0
    for (const range of ranges) {
      for (let row = range.startRow; row <= Math.min(range.endRow, used.endRow); row++) {
        for (let column = range.startColumn; column <= Math.min(range.endColumn, used.endColumn); column++) {
          if (++visited > APPLY_LIMIT * 50) break
          const formula = formulaOf(this.engine, { sheetId, row, column })
          if (!formula) continue
          const applied = applyNames(formula, names, fSheet.getSheetName())
          if (!applied.replaced || result.cells >= APPLY_LIMIT) continue
          ;(cellValue[row] ??= {})[column] = { f: applied.formula, si: null } as ICellData
          result.cells++
          result.replaced += applied.replaced
        }
      }
    }
    if (result.cells) {
      injectorOf(this.engine).get(ICommandService).syncExecuteCommand(SetRangeValuesCommand.id, { unitId: fWorkbook.getId(), subUnitId: sheetId, value: cellValue })
    }
    return result
  }

  // ----------------------------------------------------------- use in formula

  /**
   * Inserts a name where the cursor is in the formula being typed. When no cell is being
   * edited, starts editing the active cell with `=Name`.
   */
  useInFormula(name?: string): boolean {
    if (!name) return false
    const fWorkbook = this.engine.univerAPI.getActiveWorkbook() as unknown as { isCellEditing?: () => boolean; startEditing?: () => boolean } | null
    if (!fWorkbook) return false
    const editors = injectorOf(this.engine).get(IEditorService)
    const insert = (prefix: string) => {
      const editor = editors.getFocusEditor() ?? editors.getEditor()
      if (!editor) return false
      const text = (editor.getDocumentData().body?.dataStream ?? '').replace(/\r\n$/, '')
      const cursor = Math.min(text.length, Math.max(0, editor.getCursorPosition() ?? text.length))
      const inserted = `${prefix}${name}`
      const at = cursor + inserted.length
      editor.replaceText(text.slice(0, cursor) + inserted + text.slice(cursor), [{ startOffset: at, endOffset: at, collapsed: true }] as never)
      return true
    }
    if (fWorkbook.isCellEditing?.()) return insert('')
    if (!fWorkbook.startEditing?.()) return false
    // The editor is ready on the next turn; an empty cell gets `=Name`.
    setTimeout(() => {
      const editor = editors.getFocusEditor() ?? editors.getEditor()
      const text = (editor?.getDocumentData().body?.dataStream ?? '').replace(/\r\n$/, '')
      insert(text ? '' : '=')
    }, 30)
    return true
  }
}
