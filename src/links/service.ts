/**
 * Edit Links: what the workbook refers to, and Update Values, Change Source and
 * Break Link. Works on the live workbook through Univer (no DOM), so it runs
 * the same in the app and in the headless engine of the tests.
 *
 * - Update Values reads the linked workbook (any format src/io opens) and
 *   copies the values of every range a formula here refers to into the cache.
 * - Change Source points every formula at another file, then updates.
 * - Break Link replaces each formula that refers to the file with its current
 *   value and drops the link: one undo step.
 */
import { FormulaDataModel } from '@univerjs/engine-formula'
import type { FUniver, ICellData, IObjectMatrixPrimitiveType, Injector } from '@univerjs/presets'
import { ICommandService, IUndoRedoService } from '@univerjs/presets'
import { SetRangeValuesMutation, SetRangeValuesUndoMutationFactory } from '@univerjs/sheets'
import { addresses, type CachedValue, findBook, type LinkBook, type LinkName, type LinksState, rangeOf, resolveName } from './model'
import { changeSource, type ExternalReference, fileKey, findExternalReferences } from './refs'
import type { LinksStore } from './store'

export interface LinkUse {
  sheetId: string
  row: number
  column: number
  formula: string
  refs: ExternalReference[]
}

export interface LinkSummary extends LinkBook {
  /** Formula cells that refer to this workbook. */
  formulas: number
}

export interface UpdateResult {
  file: string
  cells: number
  /** Sheets the formulas refer to that the linked workbook does not have. */
  missingSheets: string[]
}

/** A workbook snapshot as src/io returns it (only the parts read here). */
export interface SourceBook {
  sheetOrder?: string[]
  sheets?: Record<string, { name?: string; cellData?: Record<number, Record<number, { v?: unknown; t?: number | null } | null> | null> } | undefined>
  resources?: Array<{ name?: string; data?: string }>
}

const ERRORS = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#SPILL!', '#CALC!', '#GETTING_DATA'])
/** Most cells copied from one whole-column reference. */
const MAX_COPY = 1_000_000

function valueOf(cell: { v?: unknown; t?: number | null } | null | undefined): CachedValue {
  const v = cell?.v
  if (v === undefined || v === null || v === '') return null
  if (cell?.t === 3) return v === 1 || v === true || v === 'TRUE'
  if (typeof v === 'number' || typeof v === 'boolean') return v
  const text = String(v)
  return ERRORS.has(text) ? { e: text } : text
}

export class LinksService {
  private readonly injector: Injector

  constructor(private readonly api: FUniver, private readonly store: LinksStore) {
    this.injector = (api as unknown as { _injector: Injector })._injector
  }

  private unitId(): string | null {
    return this.api.getActiveWorkbook()?.getId() ?? null
  }

  /** Every formula cell of the open workbook that refers to another workbook (optionally one file). */
  uses(file?: string): LinkUse[] {
    const fWorkbook = this.api.getActiveWorkbook()
    if (!fWorkbook) return []
    const unitId = fWorkbook.getId()
    const key = file ? fileKey(file) : null
    let model: FormulaDataModel | null = null
    try {
      model = this.injector.get(FormulaDataModel)
    } catch {
      model = null
    }
    const out: LinkUse[] = []
    for (const sheet of fWorkbook.getWorkbook().getSheets()) {
      const sheetId = sheet.getSheetId()
      sheet.getCellMatrix().forValue((row, column, cell) => {
        let formula = cell?.f ?? null
        if (!formula && cell?.si) formula = model?.getFormulaStringByCell(row, column, sheetId, unitId) ?? null
        if (!formula || !formula.includes('[')) return
        const refs = findExternalReferences(formula).filter((ref) => !key || fileKey(ref.file) === key)
        if (refs.length) out.push({ sheetId, row, column, formula, refs })
      })
    }
    return out
  }

  state(): LinksState {
    const unitId = this.unitId()
    return unitId ? this.store.get(unitId) : { version: 1, books: [] }
  }

  /** The workbook's links with how many formulas use each (links only typed and links only cached both included). */
  list(): LinkSummary[] {
    const uses = this.uses()
    const counts = new Map<string, number>()
    for (const use of uses) for (const key of new Set(use.refs.map((ref) => fileKey(ref.file)))) counts.set(key, (counts.get(key) ?? 0) + 1)
    return this.state().books.map((book) => ({ ...book, formulas: counts.get(fileKey(book.file)) ?? 0 }))
  }

  /** Adds entries (status "missing") for files formulas refer to that have none. Not undoable: it follows the user's edit. */
  ensureEntries(files: string[]): void {
    const unitId = this.unitId()
    if (!unitId) return
    const state = this.store.get(unitId)
    const added: LinkBook[] = []
    for (const file of files) {
      if (/^\d+$/.test(file) || findBook(state, file) || added.some((book) => fileKey(book.file) === fileKey(file))) continue
      added.push({ id: `link-${Date.now().toString(36)}-${state.books.length + added.length + 1}`, file, status: 'missing', sheets: [] })
    }
    if (added.length) this.store.set(unitId, { ...state, books: [...state.books, ...added] }, { undoable: false })
  }

  /** Values for every range the formulas refer to in `file`, read from `source`. */
  private readValues(file: string, source: SourceBook): { book: Omit<LinkBook, 'id' | 'file' | 'status'>; cells: number; missingSheets: string[] } {
    const sheetsByName = new Map<string, NonNullable<NonNullable<SourceBook['sheets']>[string]>>()
    for (const id of source.sheetOrder ?? Object.keys(source.sheets ?? {})) {
      const sheet = source.sheets?.[id]
      if (sheet?.name) sheetsByName.set(sheet.name.toLowerCase(), sheet)
    }
    // Workbook-level names of the source, as Excel's external link part keeps them.
    const names: LinkName[] = []
    const nameResource = source.resources?.find((r) => r?.name === 'SHEET_DEFINED_NAME_PLUGIN')?.data
    if (nameResource) {
      try {
        for (const entry of Object.values(JSON.parse(nameResource) as Record<string, { name?: string; formulaOrRefString?: string; localSheetId?: string }>)) {
          if (!entry?.name || !entry.formulaOrRefString) continue
          const local = entry.localSheetId && entry.localSheetId !== 'AllDefaultWorkbook' ? source.sheets?.[entry.localSheetId]?.name : undefined
          names.push({ name: entry.name, refersTo: entry.formulaOrRefString.startsWith('=') ? entry.formulaOrRefString : `=${entry.formulaOrRefString}`, ...(local ? { sheet: local } : {}) })
        }
      } catch {
        // A damaged name list: names then read as #REF!.
      }
    }
    const tempBook: LinkBook = { id: '', file, status: 'updated', sheets: [], names }
    const cells = new Map<string, Record<string, CachedValue>>()
    const missing = new Set<string>()
    let count = 0
    const copy = (sheetName: string, ref: string) => {
      const sheet = sheetsByName.get(sheetName.toLowerCase())
      if (!sheet) {
        missing.add(sheetName)
        return
      }
      const data = sheet.cellData ?? {}
      let maxRow = 0
      let maxColumn = 0
      for (const [r, line] of Object.entries(data)) {
        if (!line) continue
        maxRow = Math.max(maxRow, Number(r))
        for (const c of Object.keys(line)) maxColumn = Math.max(maxColumn, Number(c))
      }
      const range = rangeOf(ref, maxRow, maxColumn)
      if (!range) return
      const out = cells.get(sheet.name!) ?? {}
      cells.set(sheet.name!, out)
      let n = 0
      for (const address of addresses({ ...range, endRow: Math.min(range.endRow, maxRow), endColumn: Math.min(range.endColumn, maxColumn) })) {
        if (++n > MAX_COPY) break
        const at = /^([A-Z]+)(\d+)$/.exec(address)!
        let column = 0
        for (const ch of at[1]) column = column * 26 + ch.charCodeAt(0) - 64
        const value = valueOf(data[Number(at[2]) - 1]?.[column - 1])
        if (value !== null && !(address in out)) {
          out[address] = value
          count++
        }
      }
    }
    for (const use of this.uses(file)) {
      for (const ref of use.refs) {
        if (rangeOf(ref.ref)) copy(ref.sheet, ref.ref)
        else {
          const resolved = resolveName(tempBook, ref.ref, ref.sheet)
          if (resolved) copy(resolved.sheet, resolved.ref)
        }
      }
    }
    const sheets = [...cells.entries()].map(([name, values]) => ({ name, cells: values }))
    // Sheets of the source that no formula uses yet still go into the list (Excel's sheetNames).
    for (const sheet of sheetsByName.values()) if (sheet.name && !cells.has(sheet.name)) sheets.push({ name: sheet.name, cells: {} })
    return { book: { sheets, ...(names.length ? { names } : {}), updatedAt: Date.now() }, cells: count, missingSheets: [...missing] }
  }

  /** Update Values for `file` from a workbook read elsewhere (src/io). One undo step. */
  update(file: string, source: SourceBook, options: { target?: string } = {}): UpdateResult {
    const unitId = this.unitId()
    if (!unitId) throw new Error('No workbook is open.')
    const state = this.store.get(unitId)
    const { book, cells, missingSheets } = this.readValues(file, source)
    const existing = findBook(state, file)
    const next: LinkBook = {
      id: existing?.id ?? `link-${Date.now().toString(36)}`,
      file: existing?.file ?? file,
      ...((options.target ?? existing?.target) ? { target: options.target ?? existing?.target } : {}),
      status: 'updated',
      ...book,
    }
    const books = existing ? state.books.map((b) => (b === existing ? next : b)) : [...state.books, next]
    this.store.set(unitId, { ...state, books })
    return { file: next.file, cells, missingSheets }
  }

  /** Runs `work` as one undo step. */
  private group<T>(unitId: string, work: () => T): T {
    const undoRedo = this.injector.get(IUndoRedoService)
    const group = undoRedo.beginUndoRedoGroup(unitId, `links-${Date.now()}`, 'append')
    try {
      return work()
    } finally {
      group.dispose()
    }
  }

  private writeCells(unitId: string, sheetId: string, cellValue: IObjectMatrixPrimitiveType<ICellData>): void {
    const params = { unitId, subUnitId: sheetId, cellValue }
    const undo = this.injector.invoke((accessor) => SetRangeValuesUndoMutationFactory(accessor, params))
    if (this.injector.get(ICommandService).syncExecuteCommand(SetRangeValuesMutation.id, params)) {
      this.injector.get(IUndoRedoService).pushUndoRedo({ unitID: unitId, undoMutations: [{ id: SetRangeValuesMutation.id, params: undo }], redoMutations: [{ id: SetRangeValuesMutation.id, params }] })
    }
  }

  /** Points every formula that refers to `from` at `to` (a file name), then updates from `source`. One undo step. */
  changeSource(from: string, to: string, source: SourceBook, options: { target?: string } = {}): UpdateResult {
    const unitId = this.unitId()
    if (!unitId) throw new Error('No workbook is open.')
    return this.group(unitId, () => {
      const bySheet = new Map<string, IObjectMatrixPrimitiveType<ICellData>>()
      for (const use of this.uses(from)) {
        const matrix = bySheet.get(use.sheetId) ?? {}
        ;(matrix[use.row] ??= {})[use.column] = { f: changeSource(use.formula, from, to), si: null }
        bySheet.set(use.sheetId, matrix)
      }
      for (const [sheetId, matrix] of bySheet) this.writeCells(unitId, sheetId, matrix)
      const state = this.store.get(unitId)
      const old = findBook(state, from)
      const others = state.books.filter((b) => b !== old && fileKey(b.file) !== fileKey(to))
      this.store.set(unitId, { ...state, books: [...others, { id: old?.id ?? `link-${Date.now().toString(36)}`, file: to, status: 'missing', sheets: [], ...(options.target ? { target: options.target } : {}) }] })
      return this.update(to, source, options)
    })
  }

  /** Replaces every formula that refers to `file` with its current value, and forgets the link. One undo step. */
  breakLink(file: string): number {
    const fWorkbook = this.api.getActiveWorkbook()
    if (!fWorkbook) return 0
    const unitId = fWorkbook.getId()
    return this.group(unitId, () => {
      const bySheet = new Map<string, IObjectMatrixPrimitiveType<ICellData>>()
      let count = 0
      for (const use of this.uses(file)) {
        const cell = fWorkbook.getWorkbook().getSheetBySheetId(use.sheetId)?.getCellRaw(use.row, use.column)
        const matrix = bySheet.get(use.sheetId) ?? {}
        ;(matrix[use.row] ??= {})[use.column] = { v: cell?.v ?? null, t: cell?.t ?? null, f: null, si: null }
        bySheet.set(use.sheetId, matrix)
        count++
      }
      for (const [sheetId, matrix] of bySheet) this.writeCells(unitId, sheetId, matrix)
      const state = this.store.get(unitId)
      const key = fileKey(file)
      this.store.set(unitId, { ...state, books: state.books.filter((b) => fileKey(b.file) !== key) })
      return count
    })
  }
}

/** For display: `A1` keys of a cache sheet as a short range summary. */
export function cachedExtent(book: LinkBook): string {
  const counts = book.sheets.map((sheet) => `${sheet.name} (${Object.keys(sheet.cells).length})`)
  return counts.join(', ') || '(no values)'
}
