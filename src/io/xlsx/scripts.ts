import { SCRIPTS_RESOURCE } from '../../scripts/model'
import type { ExportContext, ImportContext } from './context'
import { exportExtras, importExtras, sheetExtras } from './extras'
import { CONTENT_TYPE, REL } from './package'
import { attr, child, escapeXml, fragment, insertOrdered, parseXml, text, WORKBOOK_ORDER, WORKSHEET_ORDER } from './xml'

/**
 * Scripts and macros, both ways.
 *
 * - The workbook's scripts (`SHEET_SCRIPTS_PLUGIN`, src/scripts) travel in a
 *   custom XML part (`customXml/itemN.xml`, root `<sa:scripts>` in this app's
 *   own namespace, the resource JSON as text). Excel keeps custom XML parts it
 *   does not understand and ignores them, so scripts survive an export and
 *   import here even after a trip through Excel.
 * - An imported VBA project (`xl/vbaProject.bin`) is kept byte for byte in
 *   the extras resource and written back when exporting .xlsm. VBA never runs
 *   in this app; its module source is shown read-only in the script editor.
 */

const PART = 'Macros'
export const SCRIPTS_NAMESPACE = 'urn:spreadsheet-app:scripts'
const CUSTOM_XML_PROPS = 'application/vnd.openxmlformats-officedocument.customXmlProperties+xml'
const CUSTOM_XML_PROPS_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps'
const DATASTORE_ITEM_ID = '{5C9E7A31-2B8D-4F61-9A3C-7E0D1B2F4A65}'

function base64(bytes: Uint8Array): string {
  let binary = ''
  for (let i = 0; i < bytes.length; i += 0x8000) binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
  return btoa(binary)
}

export function unbase64(value: string): Uint8Array {
  const binary = atob(value)
  const out = new Uint8Array(binary.length)
  for (let i = 0; i < binary.length; i++) out[i] = binary.charCodeAt(i)
  return out
}

export async function importScripts(ctx: ImportContext): Promise<void> {
  const rels = await ctx.pkg.rels(ctx.workbookPath)
  // VBA project: kept as is.
  const vba = rels.find((rel) => rel.type === REL.vbaProject)
  if (vba) {
    const bytes = await ctx.pkg.bytes(vba.target)
    if (bytes?.length) {
      importExtras(ctx).workbook.vbaProject = base64(bytes)
      ctx.report.info(PART, 'The VBA project (macros) was kept: it is written back when you export as .xlsm, and its code can be read in Developer > Scripts. Macros never run in this app.')
    }
    for (const sheet of ctx.sheets) {
      const codeName = attr(child(sheet.doc?.documentElement, 'sheetPr'), 'codeName')
      if (codeName) sheetExtras(ctx, sheet.id).codeName = codeName
    }
  }
  // This app's scripts, in a custom XML part.
  for (const rel of rels.filter((r) => r.type === REL.customXml)) {
    const doc = await ctx.pkg.xml(rel.target)
    const root = doc?.documentElement
    if (!root || root.namespaceURI !== SCRIPTS_NAMESPACE || root.localName !== 'scripts') continue
    try {
      const parsed = JSON.parse(text(root)) as Record<string, unknown> | null
      // Never a permission from a file: an `allowNetwork` flag (older files) is dropped (src/scripts/model.ts).
      if (parsed && typeof parsed === 'object') delete parsed.allowNetwork
      ctx.resources[SCRIPTS_RESOURCE] = parsed
    } catch {
      ctx.report.dropped(PART, 'The workbook\'s scripts could not be read (the part is damaged)')
    }
  }
}

export interface ScriptsExportOptions {
  /** Writing an .xlsm: macro-enabled workbook content type, VBA project included. */
  macroEnabled?: boolean
}

export async function exportScripts(ctx: ExportContext, options: ScriptsExportOptions = {}): Promise<void> {
  const scripts = ctx.resources[SCRIPTS_RESOURCE] as { scripts?: unknown[] } | undefined
  if (scripts && scripts.scripts?.length) {
    const item = ctx.pkg.freePath((n) => `customXml/item${n}.xml`)
    const props = item.replace(/item(\d+)\.xml$/, 'itemProps$1.xml')
    ctx.pkg.setText(item, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sa:scripts xmlns:sa="${SCRIPTS_NAMESPACE}">${escapeXml(JSON.stringify({ ...scripts, allowNetwork: undefined }))}</sa:scripts>`)
    ctx.pkg.setText(props, `<?xml version="1.0" encoding="UTF-8" standalone="no"?>\n<ds:datastoreItem ds:itemID="${DATASTORE_ITEM_ID}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs><ds:schemaRef ds:uri="${SCRIPTS_NAMESPACE}"/></ds:schemaRefs></ds:datastoreItem>`)
    await ctx.pkg.addRel(item, CUSTOM_XML_PROPS_REL, props)
    await ctx.pkg.addOverride(props, CUSTOM_XML_PROPS)
    await ctx.pkg.addDefault('xml', 'application/xml')
    await ctx.pkg.addRel(ctx.workbookPath, REL.customXml, item)
    if (scripts.scripts?.length) ctx.report.info('Scripts', `${scripts.scripts.length} script(s) were saved in the file for this app; Excel keeps them but does not run them`)
  }

  const vba = exportExtras(ctx).workbook.vbaProject
  if (!options.macroEnabled) {
    if (vba) ctx.report.dropped(PART, 'The VBA project (macros) was left out because the file is an .xlsx; export as .xlsm to keep it')
    return
  }
  await ctx.pkg.setOverride(ctx.workbookPath, CONTENT_TYPE.macroWorkbook)
  if (!vba) return
  ctx.pkg.setBytes('xl/vbaProject.bin', unbase64(vba))
  await ctx.pkg.addDefault('bin', CONTENT_TYPE.vbaProject)
  await ctx.pkg.addRel(ctx.workbookPath, REL.vbaProject, 'xl/vbaProject.bin')
  // Code names tie the workbook and each sheet to their VBA document modules.
  const extras = exportExtras(ctx)
  const root = ctx.workbookDoc.documentElement
  let workbookPr = child(root, 'workbookPr')
  if (!workbookPr) {
    ;[workbookPr] = fragment(ctx.workbookDoc, '<workbookPr/>')
    insertOrdered(root, workbookPr, WORKBOOK_ORDER)
  }
  if (!attr(workbookPr, 'codeName')) workbookPr.setAttribute('codeName', extras.workbook.workbookPr?.codeName ?? 'ThisWorkbook')
  ctx.sheets.forEach((sheet, index) => {
    const sheetRoot = sheet.doc.documentElement
    let sheetPr = child(sheetRoot, 'sheetPr')
    if (!sheetPr) {
      ;[sheetPr] = fragment(sheet.doc, '<sheetPr/>')
      insertOrdered(sheetRoot, sheetPr, WORKSHEET_ORDER)
    }
    if (!attr(sheetPr, 'codeName')) sheetPr.setAttribute('codeName', extras.sheets[sheet.id]?.codeName ?? `Sheet${index + 1}`)
  })
  ctx.report.info(PART, 'The VBA project (macros) was written back unchanged')
}

/** Parses a custom XML part's text, for tests. */
export function readScriptsPart(xmlText: string): unknown {
  const root = parseXml(xmlText)?.documentElement
  return root ? JSON.parse(text(root)) : null
}
