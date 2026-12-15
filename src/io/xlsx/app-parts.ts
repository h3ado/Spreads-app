import type { ExportContext, ImportContext } from './context'
import { REL } from './package'
import { escapeXml, text } from './xml'

/**
 * This app's own data in an .xlsx: one custom XML part per feature
 * (`customXml/itemN.xml`, root `<sa:{name}>` in the namespace
 * `urn:spreadsheet-app:{name}`, the feature's JSON as text, with a
 * `customXml/itemPropsN.xml` naming that namespace). Excel keeps custom XML parts
 * it does not understand and ignores them, so the data survives a trip through
 * Excel and comes back when the file is opened here. Scripts, notebooks, tests,
 * connections, queries and risk use the same layout in their own modules; plugins,
 * schedules, alerts and branches use this shared helper (app-data.ts).
 *
 * Everything read back is untrusted input: callers pass it through their feature's
 * own reader, which validates and caps it.
 */

export const APP_NAMESPACE_PREFIX = 'urn:spreadsheet-app:'
const CUSTOM_XML_PROPS = 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml'
const CUSTOM_XML_PROPS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps'
/** A part bigger than this is not read (plugins with their source are the largest: 20 × ~1 MB). */
const MAX_PART_CHARS = 64 * 1024 * 1024

/** A stable datastore item id per part name (Excel wants a GUID; any fixed one will do). */
export function appPartItemId(name: string): string {
  // Four FNV-1a hashes with different seeds give 32 hex digits; version 4 / variant A digits are fixed.
  const hex = [0x811c9dc5, 0x01000193, 0x5bd1e995, 0x27d4eb2f].map((seed) => {
    let h = seed
    for (let i = 0; i < name.length; i++) h = Math.imul(h ^ name.charCodeAt(i), 0x01000193) >>> 0
    return h.toString(16).toUpperCase().padStart(8, '0')
  }).join('')
  return `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-4${hex.slice(13, 16)}-A${hex.slice(17, 20)}-${hex.slice(20, 32)}}`
}

/** Adds the part `urn:spreadsheet-app:{name}` holding `value` as JSON. */
export async function writeAppPart(ctx: ExportContext, name: string, value: unknown): Promise<void> {
  const namespace = `${APP_NAMESPACE_PREFIX}${name}`
  const item = ctx.pkg.freePath((n) => `customXml/item${n}.xml`)
  const props = item.replace(/item(\d+)\.xml$/, 'itemProps$1.xml')
  ctx.pkg.setText(item, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sa:${name} xmlns:sa="${namespace}">${escapeXml(JSON.stringify(value))}</sa:${name}>`)
  ctx.pkg.setText(props, `<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n<ds:datastoreItem ds:itemID="${appPartItemId(name)}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="${namespace}"/></ds:schemaRefs></ds:datastoreItem>`)
  await ctx.pkg.addRel(item, CUSTOM_XML_PROPS_REL, props)
  await ctx.pkg.addOverride(props, CUSTOM_XML_PROPS)
  await ctx.pkg.addDefault('xml', 'application/xml')
  await ctx.pkg.addRel(ctx.workbookPath, REL.customXml, item)
}

/**
 * The parsed JSON of the part `urn:spreadsheet-app:{name}`; `undefined` when the file has
 * none, `null` when it is there but damaged (the caller reports that).
 */
export async function readAppPart(ctx: ImportContext, name: string): Promise<unknown> {
  const namespace = `${APP_NAMESPACE_PREFIX}${name}`
  const rels = await ctx.pkg.rels(ctx.workbookPath)
  for (const rel of rels.filter((r) => r.type === REL.customXml)) {
    const root = (await ctx.pkg.xml(rel.target))?.documentElement
    if (!root || root.namespaceURI !== namespace || root.localName !== name) continue
    const json = text(root)
    if (json.length > MAX_PART_CHARS) return null
    try {
      return JSON.parse(json) as unknown
    } catch {
      return null
    }
  }
  return undefined
}
