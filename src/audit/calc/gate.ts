/**
 * Manual calculation mode.
 *
 * Univer has no such mode, but it funnels every reason to recalculate through
 * one place: `FormulaCalculationTriggerService` collects the changes ("dirty
 * data") as they happen and, a few milliseconds later, starts one calculation
 * for all of them. In manual mode that last step is held back: the dirty data
 * keeps accumulating inside the service exactly as before, and Calculate Now
 * lets the next start go through. Nothing about how formulas are calculated is
 * re-implemented here.
 *
 * No DOM or UI imports: this also runs in tests.
 */
import type { Injector } from '@univerjs/presets'
import { ICommandService } from '@univerjs/presets'
import { FormulaCalculationTriggerService, mergeDirtyData, SetTriggerFormulaCalculationStartMutation } from '@univerjs/engine-formula'

type DirtyData = Parameters<typeof mergeDirtyData>[0]

interface TriggerInternals {
  _startCalculation(): void
  _flush(): void
  _pendingDirtyData: DirtyData
  _hasPendingCalculation: boolean
  _executionInProgress: boolean
  _waitingCommandQueue: unknown[]
}

const HELD = Symbol.for('spreadsheet-app.calculation-gate')

const emptyDirty = (): DirtyData => mergeDirtyData({} as DirtyData, {} as DirtyData)

/** The part of the dirty data that belongs to one sheet, and the rest. */
function splitBySheet(data: DirtyData, unitId: string, sheetId: string): { sheet: DirtyData; rest: DirtyData } {
  const sheet = emptyDirty()
  const rest = emptyDirty()
  for (const range of data.dirtyRanges ?? []) (range.unitId === unitId && range.sheetId === sheetId ? sheet : rest).dirtyRanges!.push(range)
  const maps = ['dirtyNameMap', 'dirtyDefinedNameMap', 'dirtySuperTableMap', 'dirtyUnitFeatureMap', 'dirtyUnitOtherFormulaMap', 'clearDependencyTreeCache'] as const
  for (const key of maps) {
    const source = (data[key] ?? {}) as Record<string, Record<string, unknown> | undefined>
    for (const [unit, sheets] of Object.entries(source)) {
      for (const [id, value] of Object.entries(sheets ?? {})) {
        // Names and tables are keyed by their own ids, not by sheet: they always go with the sheet being calculated.
        const own = unit === unitId && (id === sheetId || key === 'dirtyDefinedNameMap' || key === 'dirtySuperTableMap')
        const part = (own ? sheet : rest) as unknown as Record<string, Record<string, Record<string, unknown>> | undefined>
        const target = (part[key] ??= {})
        ;(target[unit] ??= {})[id] = value
      }
    }
  }
  // A forced calculation cannot be narrowed to a sheet; it stays for Calculate Now.
  rest.forceCalculation = !!data.forceCalculation
  // Whole-workbook flags (iteration, external references) travel with whichever calculation comes first.
  if (data.dirtyIterationUnits?.length) sheet.dirtyIterationUnits = [...data.dirtyIterationUnits]
  if (data.dirtyReferenceUnits?.length) sheet.dirtyReferenceUnits = [...data.dirtyReferenceUnits]
  return { sheet, rest }
}

const hasDirty = (data: DirtyData): boolean =>
  !!data.forceCalculation || (data.dirtyRanges?.length ?? 0) > 0
  || [data.dirtyNameMap, data.dirtyDefinedNameMap, data.dirtySuperTableMap, data.dirtyUnitFeatureMap, data.dirtyUnitOtherFormulaMap, data.clearDependencyTreeCache]
    .some((map) => map && Object.keys(map).length > 0)

export class CalculationGate {
  private readonly trigger: TriggerInternals
  private readonly original: () => void
  /** Calculations allowed through while in manual mode. */
  private permits = 0
  private stale = false
  private disposed = false

  /**
   * @param isManual asked each time a calculation is about to start
   * @param onStale called when results become stale, and when they are current again
   */
  constructor(private readonly injector: Injector, private readonly isManual: () => boolean, private readonly onStale: (stale: boolean) => void = () => {}) {
    this.trigger = injector.get(FormulaCalculationTriggerService) as unknown as TriggerInternals
    const trigger = this.trigger as TriggerInternals & { [HELD]?: boolean }
    if (typeof trigger._startCalculation !== 'function' || typeof trigger._flush !== 'function' || trigger[HELD]) {
      throw new Error('Manual calculation does not support this version of the formula engine.')
    }
    trigger[HELD] = true
    this.original = trigger._startCalculation
    const gate = this
    trigger._startCalculation = function (this: TriggerInternals) {
      if (!gate.disposed && gate.isManual() && gate.permits <= 0) {
        // The dirty data stays where it is, merged with whatever comes next.
        gate.setStale(true)
        return
      }
      if (gate.permits > 0) gate.permits--
      gate.original.call(this)
      gate.setStale(gate.isManual() && this._hasPendingCalculation)
    }
  }

  dispose(): void {
    this.disposed = true
    const trigger = this.trigger as TriggerInternals & { [HELD]?: boolean }
    delete (trigger as Partial<TriggerInternals>)._startCalculation
    delete trigger[HELD]
  }

  private setStale(stale: boolean): void {
    if (stale === this.stale) return
    this.stale = stale
    this.onStale(stale)
  }

  /** Whether there are changes that have not been calculated. */
  isStale(): boolean {
    return this.stale
  }

  /** Lets the next calculation through even in manual mode: a workbook that was just opened must fill its spills. */
  permitNext(): void {
    this.permits = Math.max(this.permits, 1)
  }

  /** The mode changed. Going back to automatic calculates what was held back. */
  modeChanged(): void {
    if (this.isManual()) return
    this.permits = 0
    if (this.trigger._hasPendingCalculation) this.trigger._flush()
    this.setStale(false)
  }

  /**
   * F9. In manual mode: calculates everything that changed since the last calculation.
   * With nothing waiting (or in automatic mode): recalculates the whole workbook, which
   * also refreshes volatile functions such as NOW and RAND.
   */
  calculateNow(): void {
    const { trigger } = this
    const waiting = trigger._hasPendingCalculation || trigger._waitingCommandQueue.length > 0
    this.permits = 1
    if (!waiting) {
      this.injector.get(ICommandService).syncExecuteCommand(SetTriggerFormulaCalculationStartMutation.id, { forceCalculation: true }, { onlyLocal: true })
    }
    // Starts now if the engine is idle; otherwise the permit is spent when the running calculation ends.
    trigger._flush()
  }

  /**
   * Shift+F9: calculates what changed on one sheet (and, as the engine works, the formulas
   * elsewhere that depend on it), leaving changes on other sheets waiting.
   */
  calculateSheet(unitId: string, sheetId: string): void {
    const { trigger } = this
    if (!this.isManual()) {
      this.calculateNow()
      return
    }
    // Fold in edits from the last few milliseconds first, so the split sees everything.
    this.permits = 0
    trigger._flush()
    if (trigger._executionInProgress) {
      this.calculateNow()
      return
    }
    const { sheet, rest } = splitBySheet(trigger._pendingDirtyData, unitId, sheetId)
    if (!hasDirty(sheet)) return
    trigger._pendingDirtyData = sheet
    trigger._hasPendingCalculation = true
    this.permits = 1
    trigger._flush()
    // The start moved the sheet's part out; what is left waits for the next Calculate.
    trigger._pendingDirtyData = mergeDirtyData(trigger._pendingDirtyData, rest)
    trigger._hasPendingCalculation = hasDirty(trigger._pendingDirtyData)
    this.setStale(trigger._hasPendingCalculation)
  }
}
