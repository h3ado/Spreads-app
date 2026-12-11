import { CONNECTIONS_RESOURCE, readResource } from '../../connections/model'
import type { ExportContext, ImportContext } from './context'
import { REL } from './package'
import { escapeXml, parseXml, text } from './xml'

/**
 * Data connections (src/connections) both ways, in a custom XML part of this
 * app's own (`<sa:connections>`, the resource JSON as text) like the scripts
 * part. Excel keeps custom XML parts it does not understand. Connections hold
 * no secrets (sources are resolved by the server), so the part carries none.
 *
 * Sheet ids are not stable across an Excel round trip, so each sheet reference
 * is written with the sheet's name too and matched by name on import.
 *
 * Not written: Excel's own connections.xml / queryTable parts. Excel's web
 * queries import HTML tables, not CSV or JSON, so they would not refresh the
 * same way; Excel shows the loaded values.
 */

export const CONNECTIONS_NAMESPACE = 'urn:spreadsheet-app:connections'
const PART = 'Data connections'
const CUSTOM_XML_PROPS = 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml'
const CUSTOM_XML_PROPS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps'
const DATASTORE_ITEM_ID = '{8B0E3C52-4D7A-4E19-9C26-1F5A7D3E9B40}'

type Raw = Record<string, unknown>

export async function exportConnections(ctx: ExportContext): Promise<void> {
  const resource = readResource(ctx.resources[CONNECTIONS_RESOURCE])
  if (!resource.connections.length) return
  const nameOf = (id: unknown) => ctx.sheets.find((sheet) => sheet.id === id)?.name
  const connections = resource.connections.map((connection) => {
    const out: Raw = { ...connection }
    if (connection.destination.kind === 'sheet') out.destination = { ...connection.destination, sheetName: nameOf(connection.destination.sheetId) }
    if (connection.area) out.area = { ...connection.area, sheetName: nameOf(connection.area.sheetId) }
    return out
  })
  const item = ctx.pkg.freePath((n) => `customXml/item${n}.xml`)
  const props = item.replace(/item(\d+)\.xml$/, 'itemProps$1.xml')
  ctx.pkg.setText(item, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sa:connections xmlns:sa="${CONNECTIONS_NAMESPACE}">${escapeXml(JSON.stringify({ version: 1, connections }))}</sa:connections>`)
  ctx.pkg.setText(props, `<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n<ds:datastoreItem ds:itemID="${DATASTORE_ITEM_ID}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="${CONNECTIONS_NAMESPACE}"/></ds:schemaRefs></ds:datastoreItem>`)
  await ctx.pkg.addRel(item, CUSTOM_XML_PROPS_REL, props)
  await ctx.pkg.addOverride(props, CUSTOM_XML_PROPS)
  await ctx.pkg.addDefault('xml', 'application/xml')
  await ctx.pkg.addRel(ctx.workbookPath, REL.customXml, item)
  ctx.report.info(PART, `${resource.connections.length} data connection(s) were saved in the file for this app; Excel keeps the loaded values but does not refresh them`)
}

export async function importConnections(ctx: ImportContext): Promise<void> {
  const rels = await ctx.pkg.rels(ctx.workbookPath)
  for (const rel of rels.filter((r) => r.type === REL.customXml)) {
    const doc = await ctx.pkg.xml(rel.target)
    const root = doc?.documentElement
    if (!root || root.namespaceURI !== CONNECTIONS_NAMESPACE || root.localName !== 'connections') continue
    try {
      const parsed = JSON.parse(text(root)) as { connections?: Raw[] }
      const idOf = (ref: Raw | undefined) => {
        if (!ref) return undefined
        const byName = typeof ref.sheetName === 'string' ? ctx.sheets.find((sheet) => sheet.name === ref.sheetName) : undefined
        return byName?.id ?? ctx.sheets.find((sheet) => sheet.id === ref.sheetId)?.id ?? ''
      }
      const connections = (parsed.connections ?? []).map((raw) => {
        const out: Raw = { ...raw }
        const destination = raw.destination as Raw | undefined
        if (destination?.kind === 'sheet') {
          const { sheetName: _name, ...rest } = destination
          out.destination = { ...rest, sheetId: idOf(destination) }
        }
        const area = raw.area as Raw | undefined
        if (area) {
          const { sheetName: _name, ...rest } = area
          out.area = { ...rest, sheetId: idOf(area) }
        }
        return out
      })
      const resource = readResource({ version: 1, connections })
      if (resource.connections.length) ctx.resources[CONNECTIONS_RESOURCE] = resource
    } catch {
      ctx.report.dropped(PART, 'The workbook\'s data connections could not be read (the part is damaged)')
    }
  }
}

/** Parses a connections part's text, for tests. */
export function readConnectionsPart(xmlText: string): unknown {
  const root = parseXml(xmlText)?.documentElement
  return root ? JSON.parse(text(root)) : null
}
