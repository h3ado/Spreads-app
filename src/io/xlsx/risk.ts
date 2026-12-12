import { columnName, parseCell } from '../a1'
import { isEmptyModel, readModel } from '../../risk/model'
import { RISK_RESOURCE } from '../../risk/store'
import type { ExportContext, ImportContext } from './context'
import { REL } from './package'
import { escapeXml, parseXml, text } from './xml'

/**
 * The Monte Carlo set-up (src/risk, `SHEET_RISK_PLUGIN`) and the app's RISK.* formulas, in a
 * custom XML part of this app's own (`<sa:risk>`, JSON as text), like the queries part.
 *
 * Excel has no RISK.* functions, so those cells are written to Excel as their current values
 * (each distribution at its mean). The part records each one's formula with its sheet name,
 * cell and the value written; on import the formula is put back when the cell still holds that
 * value. A cell changed in Excel keeps Excel's content, with a report line.
 *
 * Sheet ids are not stable across an Excel round trip: cells are written with sheet names.
 */

export const RISK_NAMESPACE = 'urn:spreadsheet-app:risk'
const PART = 'Risk analysis'
const CUSTOM_XML_PROPS = 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml'
const CUSTOM_XML_PROPS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps'
const DATASTORE_ITEM_ID = '{8B4E2C17-3F6A-4D9B-A1E5-7C0D2F9B6E48}'

/** A RISK.* cell as exported: the value Excel gets and the formula this app keeps. */
export interface RiskFormulaCell {
  sheetId: string
  row: number
  column: number
  formula: string
  value: unknown
}

const RISK_CALL = /(^|[^A-Za-z0-9_.])RISK\.(NORMAL|LOGNORMAL|TRIANGULAR|UNIFORM|PERT|DISCRETE)\s*\(/i
export const isRiskFormula = (formula: string): boolean => RISK_CALL.test(formula)

type Raw = Record<string, unknown>
interface PartCell { sheet: string; cell: string; formula: string; value: unknown }
interface Part { version: 1; model?: Raw; formulas?: PartCell[] }

export async function exportRisk(ctx: ExportContext): Promise<void> {
  const model = readModel(ctx.resources[RISK_RESOURCE])
  const cells = ctx.riskFormulas ?? []
  const hasModel = !isEmptyModel(model)
  if (!hasModel && !cells.length) return
  const nameOf = (id: string) => ctx.sheets.find((sheet) => sheet.id === id)?.name ?? ctx.data.sheets[id]?.name ?? id
  const part: Part = { version: 1 }
  if (hasModel) {
    const withName = <T extends { cell: { sheetId: string } }>(item: T) => ({ ...item, cell: { ...item.cell, sheetName: nameOf(item.cell.sheetId) } })
    part.model = { ...model, inputs: model.inputs.map(withName), outputs: model.outputs.map(withName) } as unknown as Raw
  }
  if (cells.length) {
    part.formulas = cells.map((cell) => ({ sheet: nameOf(cell.sheetId), cell: `${columnName(cell.column)}${cell.row + 1}`, formula: cell.formula, value: cell.value ?? null }))
  }
  const item = ctx.pkg.freePath((n) => `customXml/item${n}.xml`)
  const props = item.replace(/item(\d+)\.xml$/, 'itemProps$1.xml')
  ctx.pkg.setText(item, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sa:risk xmlns:sa="${RISK_NAMESPACE}">${escapeXml(JSON.stringify(part))}</sa:risk>`)
  ctx.pkg.setText(props, `<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n<ds:datastoreItem ds:itemID="${DATASTORE_ITEM_ID}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="${RISK_NAMESPACE}"/></ds:schemaRefs></ds:datastoreItem>`)
  await ctx.pkg.addRel(item, CUSTOM_XML_PROPS_REL, props)
  await ctx.pkg.addOverride(props, CUSTOM_XML_PROPS)
  await ctx.pkg.addDefault('xml', 'application/xml')
  await ctx.pkg.addRel(ctx.workbookPath, REL.customXml, item)
  if (hasModel) ctx.report.info(PART, `The Monte Carlo set-up (${model.inputs.length} input${model.inputs.length === 1 ? '' : 's'}, ${model.outputs.length} output${model.outputs.length === 1 ? '' : 's'}) was saved in the file for this app; Excel ignores it`)
}

/** Whether an imported cell still holds the value that was exported for it. */
function sameValue(now: unknown, exported: unknown): boolean {
  if (typeof exported === 'number' && typeof now === 'number') return now === exported || Math.abs(now - exported) <= 1e-9 * Math.max(1, Math.abs(exported))
  if ((now === undefined || now === null || now === '') && (exported === null || exported === '')) return true
  return now === exported
}

export async function importRisk(ctx: ImportContext): Promise<void> {
  const rels = await ctx.pkg.rels(ctx.workbookPath)
  for (const rel of rels.filter((r) => r.type === REL.customXml)) {
    const doc = await ctx.pkg.xml(rel.target)
    const root = doc?.documentElement
    if (!root || root.namespaceURI !== RISK_NAMESPACE || root.localName !== 'risk') continue
    let part: Part
    try {
      part = JSON.parse(text(root)) as Part
    } catch {
      ctx.report.dropped(PART, 'The Monte Carlo set-up could not be read (the part is damaged)')
      continue
    }
    const sheetByName = (name: unknown) => (typeof name === 'string' ? ctx.sheets.find((sheet) => sheet.name.toLowerCase() === name.toLowerCase()) : undefined)

    if (part.model && typeof part.model === 'object') {
      let lost = 0
      const place = (item: Raw) => {
        const cell = (item?.cell ?? {}) as Raw
        const sheet = sheetByName(cell.sheetName)
        if (!sheet) lost++
        const { sheetName: _name, ...rest } = cell
        return { ...item, cell: { ...rest, sheetId: sheet?.id ?? '' } }
      }
      const raw = part.model as { inputs?: Raw[]; outputs?: Raw[] }
      const model = readModel({ ...part.model, inputs: (raw.inputs ?? []).map(place), outputs: (raw.outputs ?? []).map(place) })
      if (!isEmptyModel(model)) {
        ctx.resources[RISK_RESOURCE] = model
        ctx.report.info(PART, `The Monte Carlo set-up (${model.inputs.length} input${model.inputs.length === 1 ? '' : 's'}, ${model.outputs.length} output${model.outputs.length === 1 ? '' : 's'}) was restored`)
      }
      if (lost) ctx.report.dropped(PART, `${lost} Monte Carlo input/output cell(s) were on sheets that are no longer in the file`)
    }

    let restored = 0
    for (const entry of Array.isArray(part.formulas) ? part.formulas : []) {
      const sheet = sheetByName(entry?.sheet)
      const at = typeof entry?.cell === 'string' ? parseCell(entry.cell) : null
      if (!sheet || !at || typeof entry.formula !== 'string') continue
      const cellData = (sheet.data.cellData ??= {}) as Record<number, Record<number, Raw>>
      const cell = cellData[at.row]?.[at.column]
      const where = `${sheet.name}!${entry.cell}`
      if (cell?.f || cell?.si || !sameValue(cell?.v, entry.value)) {
        const now = cell?.f ? `the formula ${String(cell.f)}` : cell?.v === undefined || cell?.v === null || cell?.v === '' ? 'an empty cell' : `the value ${String(cell.v)}`
        ctx.report.approximated(PART, `${where} was changed in Excel (it held ${entry.formula}, shown in Excel as its mean ${String(entry.value)}); Excel's content was kept: ${now}`)
        continue
      }
      const row = (cellData[at.row] ??= {})
      row[at.column] = { ...(cell ?? {}), f: entry.formula }
      restored++
    }
    if (restored) ctx.report.info(PART, `${restored} RISK.* formula${restored === 1 ? ' was' : 's were'} restored (Excel showed their mean values)`)
  }
}

/** Parses a risk part's text, for tests. */
export function readRiskPart(xmlText: string): unknown {
  const root = parseXml(xmlText)?.documentElement
  return root ? JSON.parse(text(root)) : null
}
