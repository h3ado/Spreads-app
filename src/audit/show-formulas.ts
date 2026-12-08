/**
 * Show Formulas (Ctrl+`): a sheet shows the text of its formulas instead of
 * their results, in columns twice as wide, as in Excel.
 *
 * It is a way of looking at a sheet, not a change to it, so nothing here goes
 * through a mutation: the document is not marked unsaved, undo is untouched,
 * and saved column widths never change.
 *  - What a cell shows is replaced in Univer's display pipeline (a
 *    `CELL_CONTENT` interceptor marked display-only), so every reader of cell
 *    values still gets the real value.
 *  - Column widths are doubled where Univer's layout ("skeleton") turns the
 *    stored widths into positions, by wrapping that one method on the skeleton
 *    of the sheet. Turning the view off removes the wrapper, and the layout is
 *    computed from the stored widths again, so widths come back exactly.
 *  - The layout is recomputed by an operation registered with Univer's render
 *    service as "changes the skeleton"; operations are not mutations.
 */
import { INTERCEPTOR_POINT, SheetInterceptorService, SheetsRenderService } from '@univerjs/preset-sheets-core'
import type { ICellData, IDisposable, Nullable } from '@univerjs/presets'
import { CommandType, ICommandService, InterceptorEffectEnum } from '@univerjs/presets'
import { FormulaDataModel } from '@univerjs/engine-formula'
import type { BehaviorSubject } from 'rxjs'
import { type Engine, injectorOf } from './sheet'

/** Tells Univer's renderer to lay the sheet out again. An operation: view state, never an edit. */
const REFRESH_VIEW_OPERATION = 'sheet-audit.operation.refresh-view'
const WRAPPED = Symbol.for('spreadsheet-app.show-formulas')
const ALIGN_LEFT = 1

interface InterceptLocation {
  unitId: string
  subUnitId: string
  row: number
  col: number
  rawData: Nullable<ICellData>
  workbook: { getStyles(): { getStyleByCell(cell: Nullable<ICellData>): Nullable<Record<string, unknown>> } }
}

interface ColumnData {
  w?: number
  hd?: number
}

interface SkeletonInternals {
  _generateColumnMatrixCache(count: number, data: Record<number, ColumnData | null | undefined>, defaultWidth?: number): unknown
  [WRAPPED]?: (() => void) | undefined
}

export class ShowFormulasController {
  /** Sheets in formula view, as `unit|sheet`. */
  private readonly on = new Set<string>()
  private readonly disposables: IDisposable[] = []

  constructor(private readonly engine: Engine, private readonly flag: BehaviorSubject<boolean>, private readonly onChange: () => void = () => {}) {
    const injector = injectorOf(engine)
    const api = engine.univerAPI
    const model = injector.get(FormulaDataModel)
    this.disposables.push(
      injector.get(ICommandService).registerCommand({ id: REFRESH_VIEW_OPERATION, type: CommandType.OPERATION, handler: () => true }),
      injector.get(SheetsRenderService).registerSkeletonChangingMutations(REFRESH_VIEW_OPERATION),
      injector.get(SheetInterceptorService).intercept(INTERCEPTOR_POINT.CELL_CONTENT, {
        // Display only: getValue and friends, copy and export keep seeing the real value.
        displayOnly: true,
        effect: InterceptorEffectEnum.Value | InterceptorEffectEnum.Style,
        // Last word on what is shown: run the other interceptors (number formats…) first, then replace.
        priority: 1000,
        handler: (cell: Nullable<ICellData>, location: InterceptLocation, next: (cell: Nullable<ICellData>) => Nullable<ICellData>) => {
          const shown = next(cell)
          if (!this.on.size || !this.on.has(`${location.unitId}|${location.subUnitId}`)) return shown
          const raw = location.rawData as Nullable<ICellData>
          if (!raw || (raw.f == null && raw.si == null)) return shown
          const formula = typeof raw.f === 'string' && raw.f ? raw.f : model.getFormulaStringByCell(location.row, location.col, location.subUnitId, location.unitId)
          if (!formula) return shown
          const style = location.workbook.getStyles().getStyleByCell(shown ?? raw) ?? {}
          // Formula text reads as text: left-aligned and without the result's number format. The cell's
          // type is left alone: calling a numeric result "text" makes Univer mark it as a number stored as text.
          return { ...shown, v: formula, p: null, s: { ...style, n: null, ht: ALIGN_LEFT }, interceptorStyle: null }
        },
      } as never),
      // Each sheet has its own layout object, made when the sheet is first shown.
      api.addEvent(api.Event.ActiveSheetChanged, () => this.sync()),
      api.addEvent(api.Event.SheetSkeletonChanged, () => this.wrapActive()),
      api.addEvent(api.Event.WorkbookDisposed, (event) => {
        for (const key of [...this.on]) if (key.startsWith(`${event.unitId}|`)) this.on.delete(key)
        this.flag.next(false)
      }),
    )
  }

  dispose(): void {
    const keys = [...this.on]
    this.on.clear()
    // Put the widths back for whatever is still on screen.
    if (keys.length) this.refresh()
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
  }

  private key(): string | null {
    const fWorkbook = this.engine.univerAPI.getActiveWorkbook()
    const fSheet = fWorkbook?.getActiveSheet()
    return fWorkbook && fSheet ? `${fWorkbook.getId()}|${fSheet.getSheetId()}` : null
  }

  isOn(): boolean {
    const key = this.key()
    return !!key && this.on.has(key)
  }

  toggle(): boolean {
    return this.set(!this.isOn())
  }

  set(on: boolean): boolean {
    const key = this.key()
    if (!key) return false
    if (on) this.on.add(key)
    else this.on.delete(key)
    this.sync()
    this.refresh()
    this.onChange()
    return on
  }

  private sync(): void {
    this.flag.next(this.isOn())
    this.wrapActive()
  }

  /** Makes the layout of the sheet in view use doubled widths while the view is on. */
  private wrapActive(): void {
    const fSheet = this.engine.univerAPI.getActiveWorkbook()?.getActiveSheet()
    const skeleton = fSheet?.getSkeleton() as unknown as SkeletonInternals | null | undefined
    const key = this.key()
    if (!skeleton || !key || typeof skeleton._generateColumnMatrixCache !== 'function') return
    if (skeleton[WRAPPED]) {
      if (!this.on.has(key)) skeleton[WRAPPED]()
      return
    }
    if (!this.on.has(key)) return
    const original = skeleton._generateColumnMatrixCache
    const hadOwn = Object.prototype.hasOwnProperty.call(skeleton, '_generateColumnMatrixCache')
    const isOn = () => this.on.has(key)
    skeleton._generateColumnMatrixCache = function (count, data, defaultWidth) {
      if (!isOn()) return original.call(this, count, data, defaultWidth)
      const doubled: Record<number, ColumnData | null | undefined> = {}
      for (const [index, column] of Object.entries(data ?? {})) {
        doubled[Number(index)] = column && column.w !== undefined ? { ...column, w: column.w * 2 } : column
      }
      // Univer falls back to 88 when a sheet has no default width.
      return original.call(this, count, doubled, (typeof defaultWidth === 'number' && defaultWidth > 0 ? defaultWidth : 88) * 2)
    }
    skeleton[WRAPPED] = () => {
      if (hadOwn) skeleton._generateColumnMatrixCache = original
      else delete (skeleton as Partial<SkeletonInternals>)._generateColumnMatrixCache
      delete skeleton[WRAPPED]
    }
  }

  /** Lays the active sheet out again and repaints it. */
  private refresh(): void {
    const fWorkbook = this.engine.univerAPI.getActiveWorkbook()
    const fSheet = fWorkbook?.getActiveSheet()
    if (!fWorkbook || !fSheet) return
    this.wrapActive()
    injectorOf(this.engine).get(ICommandService).syncExecuteCommand(REFRESH_VIEW_OPERATION, { unitId: fWorkbook.getId(), subUnitId: fSheet.getSheetId() })
  }

  /** Repaints after something else changed what cells show; used by other audit tools. */
  repaint(): void {
    this.refresh()
  }
}
