import { NOTEBOOK_RESOURCE, readNotebooks } from '../../notebook/model'
import type { ExportContext, ImportContext } from './context'
import { REL } from './package'
import { escapeXml, text } from './xml'

/**
 * Notebooks (`SHEET_NOTEBOOK_PLUGIN`, src/notebook) have no Excel equivalent.
 * They travel in a custom XML part of their own (`<sa:notebooks>` in this
 * app's namespace, the notebooks as JSON text), like the spreadsheet tests
 * (checks.ts): Excel keeps custom XML parts it does not understand and ignores
 * them, and this app reads them back. References inside notebooks are text
 * with sheet names, so they survive; a chart block that points at a chart on a
 * sheet does not (drawing ids are not kept by .xlsx) and shows "deleted".
 */

export const NOTEBOOK_NAMESPACE = 'urn:spreadsheet-app:notebooks'
const CUSTOM_XML_PROPS = 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml'
const CUSTOM_XML_PROPS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps'
const DATASTORE_ITEM_ID = '{6A1D4E93-7C2B-4B58-9E0F-2D8C5B7A1E36}'

const plural = (n: number) => `${n} notebook${n === 1 ? '' : 's'}`

export async function importNotebooks(ctx: ImportContext): Promise<void> {
  const rels = await ctx.pkg.rels(ctx.workbookPath)
  for (const rel of rels.filter((r) => r.type === REL.customXml)) {
    const root = (await ctx.pkg.xml(rel.target))?.documentElement
    if (!root || root.namespaceURI !== NOTEBOOK_NAMESPACE || root.localName !== 'notebooks') continue
    try {
      const state = readNotebooks(JSON.parse(text(root)))
      if (state.notebooks.length) {
        ctx.resources[NOTEBOOK_RESOURCE] = state
        ctx.report.info('Notebooks', `${plural(state.notebooks.length)} were read`)
      }
    } catch {
      ctx.report.dropped('Notebooks', 'The workbook\'s notebooks could not be read (the part is damaged)')
    }
  }
}

export async function exportNotebooks(ctx: ExportContext): Promise<void> {
  const state = readNotebooks(ctx.resources[NOTEBOOK_RESOURCE])
  if (!state.notebooks.length) return
  const item = ctx.pkg.freePath((n) => `customXml/item${n}.xml`)
  const props = item.replace(/item(\d+)\.xml$/, 'itemProps$1.xml')
  ctx.pkg.setText(item, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sa:notebooks xmlns:sa="${NOTEBOOK_NAMESPACE}">${escapeXml(JSON.stringify(state))}</sa:notebooks>`)
  ctx.pkg.setText(props, `<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n<ds:datastoreItem ds:itemID="${DATASTORE_ITEM_ID}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="${NOTEBOOK_NAMESPACE}"/></ds:schemaRefs></ds:datastoreItem>`)
  await ctx.pkg.addRel(item, CUSTOM_XML_PROPS_REL, props)
  await ctx.pkg.addOverride(props, CUSTOM_XML_PROPS)
  await ctx.pkg.addDefault('xml', 'application/xml')
  await ctx.pkg.addRel(ctx.workbookPath, REL.customXml, item)
  ctx.report.info('Notebooks', `${plural(state.notebooks.length)} saved in the file for this app only; Excel has no notebooks, keeps them but does not show them`)
}
