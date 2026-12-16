/**
 * The .xlsx custom XML parts of the planning features: budgets (`urn:spreadsheet-app:budgets`,
 * ./xlsx.ts) and the rolling forecast (`urn:spreadsheet-app:rolling`, ../rolling/xlsx.ts).
 * Called from src/io/xlsx/app-data.ts.
 */
import type { ExportContext, ImportContext } from '../../io/xlsx/context'
import { exportRollingPart, importRollingPart } from '../rolling/xlsx'
import { exportBudgetsPart, importBudgetsPart } from './xlsx'

export async function exportPlanningParts(ctx: ExportContext): Promise<void> {
  await exportBudgetsPart(ctx)
  await exportRollingPart(ctx)
}

export async function importPlanningParts(ctx: ImportContext): Promise<void> {
  await importBudgetsPart(ctx)
  await importRollingPart(ctx)
}
