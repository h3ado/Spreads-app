/**
 * Rolling-forecast settings in .xlsx: the custom XML part `urn:spreadsheet-app:rolling`, archive and
 * report sheets named by name. The archive and report themselves are ordinary cells (the archive
 * is a hidden sheet), so Excel shows them.
 */
import { readAppPart, writeAppPart } from '../../io/xlsx/app-parts'
import type { ExportContext, ImportContext } from '../../io/xlsx/context'
import { readSettings, ROLLING_RESOURCE } from './model'

const PART = 'rolling'
const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)
const itemsOf = (value: unknown): Record<string, unknown> => (isObject(value) && isObject(value.items) ? value.items : {})

export async function exportRollingPart(ctx: ExportContext): Promise<void> {
  const nameOf = (id: unknown) => (typeof id === 'string' ? ctx.sheets.find((s) => s.id === id)?.name : undefined)
  const out: Record<string, unknown> = {}
  for (const [key, raw] of Object.entries(itemsOf(ctx.resources[ROLLING_RESOURCE]))) {
    const settings = readSettings(raw, key)
    if (!settings) continue
    const { archiveSheetId, reportSheetId, ...rest } = settings
    out[key] = { ...rest, ...(nameOf(archiveSheetId) ? { archiveSheet: nameOf(archiveSheetId) } : {}), ...(nameOf(reportSheetId) ? { reportSheet: nameOf(reportSheetId) } : {}) }
  }
  if (!Object.keys(out).length) return
  await writeAppPart(ctx, PART, { version: 1, items: out })
  ctx.report.info('Rolling forecast', 'The rolling-forecast settings and roll log were saved for this app; the forecast archive is an ordinary (hidden) sheet.')
}

export async function importRollingPart(ctx: ImportContext): Promise<void> {
  const raw = await readAppPart(ctx, PART)
  if (raw === null) {
    ctx.report.dropped('Rolling forecast', 'The rolling-forecast settings could not be read (the part is damaged)')
    return
  }
  if (raw === undefined) return
  const idOf = (name: unknown) => (typeof name === 'string' ? ctx.sheets.find((s) => s.name.toLowerCase() === name.toLowerCase())?.id : undefined)
  const items: Record<string, unknown> = {}
  for (const [key, value] of Object.entries(itemsOf(raw)).slice(0, 100)) {
    if (!isObject(value)) continue
    const { archiveSheet, reportSheet, ...rest } = value
    const settings = readSettings({ ...rest, ...(idOf(archiveSheet) ? { archiveSheetId: idOf(archiveSheet) } : {}), ...(idOf(reportSheet) ? { reportSheetId: idOf(reportSheet) } : {}) }, key)
    if (settings) items[key] = settings
  }
  if (!Object.keys(items).length) return
  ctx.resources[ROLLING_RESOURCE] = { version: 1, items }
  ctx.report.info('Rolling forecast', 'The rolling-forecast settings and roll log were read.')
}
