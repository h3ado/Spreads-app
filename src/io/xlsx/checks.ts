import { CHECKS_RESOURCE, readChecks } from '../../checks/model'
import type { ExportContext, ImportContext } from './context'
import { REL } from './package'
import { escapeXml, text } from './xml'

/**
 * Spreadsheet tests (`SHEET_CHECKS_PLUGIN`, src/checks) travel in a custom XML
 * part of their own (`<sa:checks>` in this app's namespace, the rules as JSON
 * text), like the scripts part (scripts.ts). Excel keeps custom XML parts it
 * does not understand and ignores them. Rules name their sheet by name in the
 * file, since sheet ids are not kept by .xlsx.
 */

export const CHECKS_NAMESPACE = 'urn:spreadsheet-app:checks'
const CUSTOM_XML_PROPS = 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml'
const CUSTOM_XML_PROPS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps'
const DATASTORE_ITEM_ID = '{8E2B6C14-5A3F-4D7E-B1C9-3F6A2D8E9B47}'

export async function importChecks(ctx: ImportContext): Promise<void> {
  const rels = await ctx.pkg.rels(ctx.workbookPath)
  for (const rel of rels.filter((r) => r.type === REL.customXml)) {
    const root = (await ctx.pkg.xml(rel.target))?.documentElement
    if (!root || root.namespaceURI !== CHECKS_NAMESPACE || root.localName !== 'checks') continue
    try {
      const raw = JSON.parse(text(root)) as { rules?: Array<Record<string, unknown>> }
      const byName = new Map(ctx.sheets.map((sheet) => [sheet.name.toLowerCase(), sheet.id]))
      const rules = (raw.rules ?? []).map(({ sheet, ...rule }) => ({ ...rule, sheetId: byName.get(String(sheet ?? '').toLowerCase()) ?? ctx.sheets[0]?.id }))
      const state = readChecks({ rules })
      if (state.rules.length) {
        ctx.resources[CHECKS_RESOURCE] = state
        ctx.report.info('Spreadsheet tests', `${state.rules.length} spreadsheet test(s) were read`)
      }
    } catch {
      ctx.report.dropped('Spreadsheet tests', 'The workbook\'s spreadsheet tests could not be read (the part is damaged)')
    }
  }
}

export async function exportChecks(ctx: ExportContext): Promise<void> {
  const state = readChecks(ctx.resources[CHECKS_RESOURCE])
  if (!state.rules.length) return
  const names = new Map(ctx.sheets.map((sheet) => [sheet.id, sheet.name]))
  const rules = state.rules.map(({ sheetId, ...rule }) => ({ ...rule, sheet: names.get(sheetId) ?? '' }))
  const item = ctx.pkg.freePath((n) => `customXml/item${n}.xml`)
  const props = item.replace(/item(\d+)\.xml$/, 'itemProps$1.xml')
  ctx.pkg.setText(item, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sa:checks xmlns:sa="${CHECKS_NAMESPACE}">${escapeXml(JSON.stringify({ version: 1, rules }))}</sa:checks>`)
  ctx.pkg.setText(props, `<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n<ds:datastoreItem ds:itemID="${DATASTORE_ITEM_ID}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="${CHECKS_NAMESPACE}"/></ds:schemaRefs></ds:datastoreItem>`)
  await ctx.pkg.addRel(item, CUSTOM_XML_PROPS_REL, props)
  await ctx.pkg.addOverride(props, CUSTOM_XML_PROPS)
  await ctx.pkg.addDefault('xml', 'application/xml')
  await ctx.pkg.addRel(ctx.workbookPath, REL.customXml, item)
  ctx.report.info('Spreadsheet tests', `${state.rules.length} spreadsheet test(s) were saved in the file for this app; Excel keeps them but does not run them`)
}
