/**
 * Reads the live workbook's circularity state on the UI thread: the circular-reference cells
 * the engine reported after its last calculation (with ./hook.ts's statistics), the
 * workbook's iteration settings and the breaker. Facade only: runs in headless tests.
 */
import type { FUniver, Injector } from '@univerjs/presets'
import { FormulaDataModel } from '@univerjs/engine-formula'
import { findBreaker } from './breaker'
import { type CircularityState, type CircularRecord, circularityState, type IterationSettings } from './model'

export const DEFAULT_SETTINGS: IterationSettings = { iterativeCalculation: false, maxIterations: 100, maxChange: 0.001 }

export function iterationSettings(api: FUniver): IterationSettings {
  try {
    const settings = api.getActiveWorkbook()?.getWorkbook().getCalculationSettings?.()
    return {
      iterativeCalculation: settings?.iterativeCalculation ?? false,
      maxIterations: settings?.maxIterations ?? DEFAULT_SETTINGS.maxIterations,
      maxChange: settings?.maxChange ?? DEFAULT_SETTINGS.maxChange,
    }
  } catch {
    return DEFAULT_SETTINGS
  }
}

export function circularRecords(injector: Injector, unitId: string): CircularRecord[] {
  return injector.get(FormulaDataModel).getCircularReferences(unitId) as unknown as CircularRecord[]
}

export function readCircularity(injector: Injector, api: FUniver): CircularityState {
  const workbook = api.getActiveWorkbook()
  if (!workbook) return circularityState([], DEFAULT_SETTINGS, null)
  return circularityState(circularRecords(injector, workbook.getId()), iterationSettings(api), findBreaker(workbook))
}
