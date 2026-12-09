import { modelToNames, namesToModel, type SolverModel } from '../../analysis/solver/model'
import type { ExportContext, ImportContext } from './context'
import { addExportName, DEFINED_NAME_RESOURCE, type UniverDefinedName, WORKBOOK_SCOPE } from './names'

/**
 * Solver models <-> Excel's Solver add-in names.
 *
 * Excel keeps each sheet's Solver model as hidden sheet-level defined names:
 * `solver_opt` (objective), `solver_typ` (1 max, 2 min, 3 value of), `solver_val`,
 * `solver_adj` (variable cells), `solver_num` and `solver_lhsN`/`solver_relN`/
 * `solver_rhsN` per constraint (rel 1 <=, 2 =, 3 >=, 4 int, 5 bin, 6 dif),
 * `solver_eng` (1 GRG, 2 Simplex LP, 3 Evolutionary), `solver_neg` and the option
 * names. This app keeps them in the SHEET_SOLVER_PLUGIN resource
 * (`{ version: 1, models: { [sheetId]: SolverModel } }`, src/analysis/store.ts);
 * on import the names move from the defined-name resource into it, on export they
 * are written back hidden and sheet-scoped, as Excel writes them.
 */

const SOLVER_RESOURCE = 'SHEET_SOLVER_PLUGIN'
const PREFIX = /^solver_/i

export function importSolver(ctx: ImportContext): void {
  const names = ctx.resources[DEFINED_NAME_RESOURCE] as Record<string, UniverDefinedName> | undefined
  if (!names) return
  const bySheet = new Map<string, Record<string, string>>()
  for (const [id, item] of Object.entries(names)) {
    if (!item || !PREFIX.test(item.name)) continue
    let sheetId = item.localSheetId && item.localSheetId !== WORKBOOK_SCOPE ? item.localSheetId : null
    // Workbook-level Solver names (very old files): the sheet their references name, else the first sheet.
    if (!sheetId) {
      const named = /^=?'?([^'!]+)'?!/.exec(item.formulaOrRefString)?.[1]
      sheetId = ctx.sheets.find((sheet) => sheet.name === named)?.id ?? ctx.sheets[0]?.id ?? null
    }
    if (!sheetId) continue
    const list = bySheet.get(sheetId) ?? {}
    list[item.name.replace(PREFIX, '').toLowerCase()] ??= item.formulaOrRefString
    bySheet.set(sheetId, list)
    delete names[id]
  }
  if (!Object.keys(names).length) delete ctx.resources[DEFINED_NAME_RESOURCE]
  const models: Record<string, SolverModel> = {}
  for (const [sheetId, raw] of bySheet) {
    const sheet = ctx.sheets.find((candidate) => candidate.id === sheetId)
    const model = sheet && namesToModel(raw, sheet.name)
    if (model) models[sheetId] = model
  }
  if (Object.keys(models).length) {
    ctx.resources[SOLVER_RESOURCE] = { version: 1, models }
    ctx.report.info('Solver', 'Solver models were imported; open Data > Solver on their sheets to use them')
  }
}

export function exportSolver(ctx: ExportContext): void {
  const state = ctx.resources[SOLVER_RESOURCE] as { models?: Record<string, SolverModel> } | undefined
  for (const [sheetId, model] of Object.entries(state?.models ?? {})) {
    const sheet = ctx.sheets.find((candidate) => candidate.id === sheetId)
    if (!sheet || !model) continue
    for (const { name, formula } of modelToNames(model, sheet.name)) {
      addExportName(ctx, { name, localSheetId: sheet.index, hidden: true, formula })
    }
  }
}
