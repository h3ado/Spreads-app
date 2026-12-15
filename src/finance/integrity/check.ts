/**
 * Runs the integrity checks for the live workbook in the formula worker (the audit
 * engine's `integrityCheck`), so a big model is checked without blocking the grid.
 * The UI thread passes what only it knows: the circular references its engine reported
 * and the iterative-calculation switch. Loaded on the first check.
 */
import type { FUniver, Injector } from '@univerjs/presets'
import { circularCells } from '../../audit/model-check'
import { connectAuditEngine } from '../../audit/worker'
import { MAX_FORMULAS } from './view'
import type { IntegrityCheckRequest, IntegrityResult, IntegritySettings } from './types'

export function iterativeOn(api: FUniver): boolean {
  try {
    return !!api.getActiveWorkbook()?.getWorkbook().getCalculationSettings?.()?.iterativeCalculation
  } catch {
    return false
  }
}

export async function checkIntegrity(injector: Injector, api: FUniver, unitId: string, settings: IntegritySettings, extra: Partial<IntegrityCheckRequest> = {}): Promise<IntegrityResult> {
  return connectAuditEngine(injector).integrityCheck({
    unitId,
    settings,
    circular: circularCells(injector, unitId),
    iterative: iterativeOn(api),
    maxFormulas: MAX_FORMULAS,
    includeIgnored: true,
    ...extra,
  })
}
