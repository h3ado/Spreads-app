import { QUERIES_RESOURCE, readResource } from '../../query/model'
import type { ExportContext, ImportContext } from './context'
import { REL } from './package'
import { escapeXml, parseXml, text } from './xml'

/**
 * Queries (src/query, Power Query-style cleaning steps) both ways, in a custom XML
 * part of this app's own (`<sa:queries>`, the resource JSON as text), like the
 * data connections part. Excel keeps custom XML parts it does not understand and
 * shows the loaded values.
 *
 * Sheet ids are not stable across an Excel round trip, so each sheet reference
 * (a range source, a sheet destination, the loaded area) is written with the
 * sheet's name too and matched by name on import.
 *
 * Not written: Excel's own Power Query parts (the DataMashup package with M code).
 */

export const QUERIES_NAMESPACE = 'urn:spreadsheet-app:queries'
const PART = 'Queries'
const CUSTOM_XML_PROPS = 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml'
const CUSTOM_XML_PROPS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps'
const DATASTORE_ITEM_ID = '{3D7A9B21-6E4C-4F80-8B15-9C2E5A1F7D63}'

type Raw = Record<string, unknown>

/** The places a query refers to a sheet. */
const SHEET_REFS = ['source', 'destination', 'area'] as const

export async function exportQueries(ctx: ExportContext): Promise<void> {
  const resource = readResource(ctx.resources[QUERIES_RESOURCE])
  if (!resource.queries.length) return
  const nameOf = (id: unknown) => ctx.sheets.find((sheet) => sheet.id === id)?.name
  const queries = resource.queries.map((query) => {
    const out: Raw = { ...query }
    for (const key of SHEET_REFS) {
      const ref = query[key] as Raw | null | undefined
      if (ref && typeof ref.sheetId === 'string') out[key] = { ...ref, sheetName: nameOf(ref.sheetId) }
    }
    return out
  })
  const item = ctx.pkg.freePath((n) => `customXml/item${n}.xml`)
  const props = item.replace(/item(\d+)\.xml$/, 'itemProps$1.xml')
  ctx.pkg.setText(item, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sa:queries xmlns:sa="${QUERIES_NAMESPACE}">${escapeXml(JSON.stringify({ version: 1, queries }))}</sa:queries>`)
  ctx.pkg.setText(props, `<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n<ds:datastoreItem ds:itemID="${DATASTORE_ITEM_ID}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="${QUERIES_NAMESPACE}"/></ds:schemaRefs></ds:datastoreItem>`)
  await ctx.pkg.addRel(item, CUSTOM_XML_PROPS_REL, props)
  await ctx.pkg.addOverride(props, CUSTOM_XML_PROPS)
  await ctx.pkg.addDefault('xml', 'application/xml')
  await ctx.pkg.addRel(ctx.workbookPath, REL.customXml, item)
  ctx.report.info(PART, `${resource.queries.length} quer${resource.queries.length === 1 ? 'y was' : 'ies were'} saved in the file for this app; Excel keeps the loaded values but does not run them`)
}

export async function importQueries(ctx: ImportContext): Promise<void> {
  const rels = await ctx.pkg.rels(ctx.workbookPath)
  for (const rel of rels.filter((r) => r.type === REL.customXml)) {
    const doc = await ctx.pkg.xml(rel.target)
    const root = doc?.documentElement
    if (!root || root.namespaceURI !== QUERIES_NAMESPACE || root.localName !== 'queries') continue
    try {
      const parsed = JSON.parse(text(root)) as { queries?: Raw[] }
      const idOf = (ref: Raw) => {
        const byName = typeof ref.sheetName === 'string' ? ctx.sheets.find((sheet) => sheet.name === ref.sheetName) : undefined
        return byName?.id ?? ctx.sheets.find((sheet) => sheet.id === ref.sheetId)?.id ?? ''
      }
      const queries = (parsed.queries ?? []).map((raw) => {
        const out: Raw = { ...raw }
        for (const key of SHEET_REFS) {
          const ref = raw[key] as Raw | null | undefined
          if (ref && typeof ref === 'object' && 'sheetId' in ref) {
            const { sheetName: _name, ...rest } = ref
            out[key] = { ...rest, sheetId: idOf(ref) }
          }
        }
        return out
      })
      const resource = readResource({ version: 1, queries })
      if (resource.queries.length) ctx.resources[QUERIES_RESOURCE] = resource
    } catch {
      ctx.report.dropped(PART, 'The workbook\'s queries could not be read (the part is damaged)')
    }
  }
}

/** Parses a queries part's text, for tests. */
export function readQueriesPart(xmlText: string): unknown {
  const root = parseXml(xmlText)?.documentElement
  return root ? JSON.parse(text(root)) : null
}
