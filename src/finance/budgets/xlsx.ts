/**
 * Budgets in .xlsx: the `SHEET_FIN_BUDGETS_PLUGIN` items travel in the custom XML part
 * `urn:spreadsheet-app:budgets` (src/io/xlsx/app-parts.ts), sheets named by name (.xlsx does not
 * keep sheet ids). A template's manifest goes the same way, so an owner can fill the template in
 * Excel and send the .xlsx back. Everything read is untrusted and passes `readItem`.
 */
import { readAppPart, writeAppPart } from '../../io/xlsx/app-parts'
import type { ExportContext, ImportContext } from '../../io/xlsx/context'
import { BUDGETS_RESOURCE, readItem } from './model'

const PART = 'budgets'
const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)
const itemsOf = (value: unknown): Record<string, unknown> => (isObject(value) && isObject(value.items) ? value.items : {})

export async function exportBudgetsPart(ctx: ExportContext): Promise<void> {
  const items = itemsOf(ctx.resources[BUDGETS_RESOURCE])
  if (!Object.keys(items).length) return
  const nameOf = (sheetId: unknown) => (typeof sheetId === 'string' ? ctx.sheets.find((s) => s.id === sheetId)?.name : undefined)
  const out: Record<string, unknown> = {}
  for (const [key, raw] of Object.entries(items)) {
    const item = readItem(raw, key) as Record<string, unknown> | null
    if (!item) continue
    if (key === 'budget') {
      const { statusSheetId, managed, ...rest } = item
      out[key] = {
        ...rest,
        ...(nameOf(statusSheetId) ? { statusSheet: nameOf(statusSheetId) } : {}),
        ...(isObject(managed) ? { managedSheets: Object.fromEntries(Object.entries(managed).flatMap(([id, v]) => (nameOf(id) ? [[nameOf(id), v]] : []))) } : {}),
      }
    } else if (key.startsWith('section:')) {
      const { sheetId, ...rest } = item
      const sheet = nameOf(sheetId)
      if (sheet) out[key] = { ...rest, sheet }
    } else out[key] = item
  }
  if (!Object.keys(out).length) return
  await writeAppPart(ctx, PART, { version: 1, items: out })
  const sections = Object.keys(out).filter((k) => k.startsWith('section:')).length
  ctx.report.info('Budget', out.manifest
    ? 'The budget template’s submission manifest was saved for this app (Excel keeps it); fill in the blue cells and send the file back.'
    : `The budget (${sections} section${sections === 1 ? '' : 's'}, their status and submission history) was saved for this app; Excel ignores it.`)
}

export async function importBudgetsPart(ctx: ImportContext): Promise<void> {
  const raw = await readAppPart(ctx, PART)
  if (raw === null) {
    ctx.report.dropped('Budget', 'The workbook’s budget data could not be read (the part is damaged)')
    return
  }
  if (raw === undefined) return
  const idOf = (name: unknown) => (typeof name === 'string' ? ctx.sheets.find((s) => s.name.toLowerCase() === name.toLowerCase())?.id : undefined)
  const items: Record<string, unknown> = {}
  let lost = 0
  for (const [key, value] of Object.entries(itemsOf(raw)).slice(0, 1000)) {
    if (!isObject(value)) continue
    let candidate: unknown = value
    if (key === 'budget') {
      const { statusSheet, managedSheets, ...rest } = value
      const managed = isObject(managedSheets) ? Object.fromEntries(Object.entries(managedSheets).flatMap(([name, v]) => (idOf(name) ? [[idOf(name), v]] : []))) : undefined
      candidate = { ...rest, ...(idOf(statusSheet) ? { statusSheetId: idOf(statusSheet) } : {}), ...(managed ? { managed } : {}) }
    } else if (key.startsWith('section:')) {
      const { sheet, ...rest } = value
      const sheetId = idOf(sheet)
      if (!sheetId) {
        lost++
        continue
      }
      candidate = { ...rest, sheetId }
    }
    const item = readItem(candidate, key)
    if (item) items[key] = item
  }
  if (!Object.keys(items).length) return
  ctx.resources[BUDGETS_RESOURCE] = { version: 1, items }
  ctx.report.info('Budget', items.manifest ? 'This is a budget template: fill in the blue cells, save, and send it back.' : 'The budget’s sections, status and submission history were read.')
  if (lost) ctx.report.dropped('Budget', `${lost} budget section${lost === 1 ? '' : 's'} on a sheet that is not in the file ${lost === 1 ? 'was' : 'were'} left out`)
}
