import { columnName, parseCell } from '../a1'
import { readItem, SCENARIOS_RESOURCE, type ScenarioItem, type ScenarioSet } from '../../finance/scenarios/model'
import { readAppPart, writeAppPart } from './app-parts'
import type { ExportContext, ImportContext } from './context'
import { splitSheetRef } from './context'
import { DEFINED_NAME_RESOURCE, type UniverDefinedName } from './names'
import { child, fragment, insertOrdered, WORKSHEET_ORDER, xml } from './xml'

/**
 * Live scenario sets (src/finance/scenarios, `SHEET_FIN_SCENARIOS_PLUGIN`) in .xlsx:
 *
 * - The scenario inputs block is ordinary cells, INDEX/MATCH formulas, a data-validation
 *   list and defined names, so Excel keeps it working: choosing in the selector cell
 *   switches the model in Excel too. SCENARIO() / SCENARIO.VALUE() are this app's functions
 *   and are written as their values (formulaFilter in whatif.ts, via the app function names).
 * - Each scenario is also written as an Excel scenario on the block's sheet whose one
 *   changing cell is the selector (value = the scenario's name), so Excel's Scenario Manager
 *   lists Base/Bull/Bear and "Show" switches the same live way.
 * - The set itself and saved tornados travel in the custom XML part
 *   `urn:spreadsheet-app:scenarios`, sheets named by name (ids are not kept by .xlsx).
 */

const PART = 'scenarios'
/** Comment that marks the Excel scenarios written for a live set (they are not imported into Scenario Manager again). */
export const LIVE_SCENARIO_COMMENT = 'Live scenario: sets the Scenario_Active selector (Finance › Scenarios in Spreadsheet App)'

const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)

function items(resources: Record<string, unknown>): Array<[string, ScenarioItem]> {
  const raw = resources[SCENARIOS_RESOURCE]
  const entries = isObject(raw) && isObject(raw.items) ? Object.entries(raw.items) : []
  return entries.flatMap(([id, value]) => {
    const item = readItem(value, id)
    return item ? [[id, item] as [string, ScenarioItem]] : []
  })
}

/** The selector cell of the block (from the defined name), with its sheet's name. */
function selectorOf(ctx: ExportContext): { sheet: string; row: number; column: number } | null {
  const names = Object.values((ctx.resources[DEFINED_NAME_RESOURCE] ?? {}) as Record<string, UniverDefinedName>)
  const found = names.find((n) => n.name?.toLowerCase() === 'scenario_active')
  if (!found) return null
  const { sheet, ref } = splitSheetRef(found.formulaOrRefString.replace(/^=/, ''))
  const cell = parseCell(ref.replace(/\$/g, ''))
  return sheet && cell ? { sheet, ...cell } : null
}

const plural = (n: number, word: string) => `${n} ${word}${n === 1 ? '' : 's'}`

export async function exportLiveScenarios(ctx: ExportContext): Promise<void> {
  const all = items(ctx.resources)
  if (!all.length) return
  const nameOf = (sheetId: string) => ctx.sheets.find((s) => s.id === sheetId)?.name
  const set = all.map(([, item]) => item).find((item): item is ScenarioSet => item.kind === 'set')

  if (set?.block) {
    const selector = selectorOf(ctx)
    const sheet = selector && ctx.sheets.find((s) => s.name.toLowerCase() === selector.sheet.toLowerCase())
    if (selector && sheet) {
      const address = `${columnName(selector.column)}${selector.row + 1}`
      const markup = set.scenarios.map((scenario) => xml('scenario', { name: scenario.name.slice(0, 255), count: 1, comment: LIVE_SCENARIO_COMMENT }, xml('inputCells', { r: address, val: scenario.name })))
      const root = sheet.doc.documentElement
      const existing = child(root, 'scenarios')
      if (existing) {
        for (const text of markup) for (const node of fragment(sheet.doc, text)) existing.appendChild(node)
        const sqref = new Set((existing.getAttribute('sqref') ?? '').split(/\s+/).filter(Boolean))
        sqref.add(address)
        existing.setAttribute('sqref', [...sqref].join(' '))
      } else {
        const [el] = fragment(sheet.doc, xml('scenarios', { current: 0, show: 0, sqref: address }, ...markup))
        insertOrdered(root, el, WORKSHEET_ORDER)
      }
      ctx.report.info('Scenarios', `The live scenario set (${plural(set.scenarios.length, 'scenario')}) was written as Excel scenarios that set the selector on ${sheet.name}; the scenario inputs block keeps working in Excel`)
    } else {
      ctx.report.dropped('Scenarios', 'The scenario inputs block\'s selector (Scenario_Active) was not found, so the live scenarios were not written as Excel scenarios')
    }
  }

  // The set and saved tornados, for this app (sheet ids become names).
  const out: Record<string, unknown> = {}
  for (const [id, item] of all) {
    if (item.kind === 'set') {
      out[id] = item
      continue
    }
    const sheetOf = (sheetId: string) => nameOf(sheetId)
    const at = sheetOf(item.at.sheetId)
    const output = sheetOf(item.output.sheetId)
    if (at === undefined || output === undefined || item.inputs.some((input) => sheetOf(input.cell.sheetId) === undefined)) continue
    out[id] = {
      ...item,
      at: { ...item.at, sheetId: at },
      output: { ...item.output, sheetId: output },
      inputs: item.inputs.map((input) => ({ ...input, cell: { ...input.cell, sheetId: sheetOf(input.cell.sheetId) } })),
    }
  }
  if (Object.keys(out).length) {
    await writeAppPart(ctx, PART, { version: 1, items: out })
    ctx.report.info('Scenarios', 'Scenario sets and tornado set-ups were saved in the file for this app; SCENARIO() and SCENARIO.VALUE() cells are written as their values for Excel')
  }
}

/** After whatif.ts and the cells: the set and tornados back, sheet names to ids. */
export async function importLiveScenarios(ctx: ImportContext): Promise<void> {
  const raw = await readAppPart(ctx, PART)
  if (raw === undefined) return
  if (raw === null) {
    ctx.report.dropped('Scenarios', 'The workbook\'s scenario sets could not be read (the part is damaged)')
    return
  }
  const idOf = (name: unknown) => (typeof name === 'string' ? ctx.sheets.find((sheet) => sheet.name.toLowerCase() === name.toLowerCase())?.id : undefined)
  const out: Record<string, unknown> = {}
  const rawItems = isObject(raw) && isObject(raw.items) ? raw.items : {}
  for (const [id, value] of Object.entries(rawItems).slice(0, 200)) {
    if (!isObject(value)) continue
    if (value.kind === 'tornado') {
      const map = (cell: unknown) => (isObject(cell) ? { ...cell, sheetId: idOf(cell.sheetId) } : cell)
      const inputs = Array.isArray(value.inputs) ? value.inputs.map((input) => (isObject(input) ? { ...input, cell: map(input.cell) } : input)) : []
      const item = readItem({ ...value, at: map(value.at), output: map(value.output), inputs }, id)
      if (item) out[id] = item
      continue
    }
    const item = readItem(value, id)
    if (item) out[id] = item
  }
  if (!Object.keys(out).length) return
  ctx.resources[SCENARIOS_RESOURCE] = { version: 1, items: out }
  // The Excel scenarios written for the live set are not Scenario Manager scenarios of their own.
  const whatIf = ctx.resources.SHEET_WHATIF_PLUGIN as { scenarios?: Record<string, Array<{ comment?: string }>> } | undefined
  if (whatIf?.scenarios) {
    for (const [sheetId, list] of Object.entries(whatIf.scenarios)) {
      const kept = list.filter((scenario) => scenario.comment !== LIVE_SCENARIO_COMMENT)
      if (kept.length) whatIf.scenarios[sheetId] = kept
      else delete whatIf.scenarios[sheetId]
    }
  }
  ctx.report.info('Scenarios', 'Scenario sets and tornado set-ups were read')
}

