import type ExcelJS from 'exceljs'
import { protectedRangesXml, type ProtectionState } from '../../workbook/protection/model'
import type { ExportContext, ImportContext } from './context'
import { attributesOf, exportExtras, importExtras, sheetExtras } from './extras'
import { areaOut, parseArea } from './ranges'
import { child, fragment, insertOrdered, serializeNode, WORKBOOK_ORDER, WORKSHEET_ORDER, xml } from './xml'

/**
 * Sheet and workbook protection.
 *
 * Excel stores protection as flags plus a password *hash* (legacy 16-bit `password`,
 * or algorithmName/hashValue/saltValue/spinCount). No password is ever read, kept or
 * written in clear: the hash attributes are kept exactly as they were (in the
 * SHEET_XLSX_EXTRAS_PLUGIN resource) and written back, so Excel asks for the same
 * password after a round trip. Which cells are unlocked (or have hidden formulas) is
 * kept as ranges with them.
 *
 * Once a workbook is open, its protection is owned by the app
 * (SHEET_EXCEL_PROTECTION_PLUGIN, src/workbook/protection): seeded from these
 * kept attributes, enforced, and lifted by checking the typed password against
 * the kept hash. When that resource is present it is what gets exported (a
 * password set in the app is stored only as Excel's SHA-512 hash). Univer's own
 * worksheet protection becomes Excel sheet protection without a password, and Univer
 * range protection becomes locked cells on a protected sheet whose other used cells
 * are unlocked.
 */

const PART = 'Protection'
const WORKSHEET_PROTECTION = 'SHEET_WORKSHEET_PROTECTION_PLUGIN'
const RANGE_PROTECTION = 'SHEET_RANGE_PROTECTION_PLUGIN'
/** The app's protection state (src/workbook/protection/feature.ts). */
export const EXCEL_PROTECTION_RESOURCE = 'SHEET_EXCEL_PROTECTION_PLUGIN'

function appProtection(resources: Record<string, unknown>): Partial<ProtectionState> | null {
  const value = resources[EXCEL_PROTECTION_RESOURCE] as Partial<ProtectionState> | undefined
  return value && typeof value === 'object' ? value : null
}

export type CellProtection = Map<string, { unlocked: Array<[number, number]>; hidden: Array<[number, number]> }>

/** Collapses cells into A1 ranges (runs along rows, then merged down when they line up). */
export function cellsToRanges(cells: Array<[number, number]>): string[] {
  const byRow = new Map<number, number[]>()
  for (const [r, c] of cells) byRow.set(r, [...(byRow.get(r) ?? []), c])
  const runs: Array<{ r1: number; r2: number; c1: number; c2: number }> = []
  for (const r of [...byRow.keys()].sort((a, b) => a - b)) {
    const columns = byRow.get(r)!.sort((a, b) => a - b)
    let start = columns[0]
    for (let i = 1; i <= columns.length; i++) {
      if (i < columns.length && columns[i] === columns[i - 1] + 1) continue
      const end = columns[i - 1]
      const above = runs.find((run) => run.r2 === r - 1 && run.c1 === start && run.c2 === end)
      if (above) above.r2 = r
      else runs.push({ r1: r, r2: r, c1: start, c2: end })
      start = columns[i]
    }
  }
  return runs.map((run) => areaOut({ startRow: run.r1, endRow: run.r2, startColumn: run.c1, endColumn: run.c2 }))
}

export function importProtection(ctx: ImportContext, cells: CellProtection): void {
  for (const sheet of ctx.sheets) {
    const root = sheet.doc?.documentElement
    const protection = child(root, 'sheetProtection')
    const protectedRanges = child(root, 'protectedRanges')
    if (protection) {
      const extras = sheetExtras(ctx, sheet.id)
      extras.protection = attributesOf(protection)
      const found = cells.get(sheet.id)
      if (found?.unlocked.length) extras.unlocked = cellsToRanges(found.unlocked)
      if (found?.hidden.length) extras.hiddenFormulas = cellsToRanges(found.hidden)
      if (extras.protection.sheet === '1' || extras.protection.sheet === 'true') {
        ctx.report.info(PART, `${sheet.name} is protected; Review > Unprotect Sheet asks for the password set in Excel`)
      }
    }
    if (protectedRanges) {
      sheetExtras(ctx, sheet.id).protectedRanges = serializeNode(protectedRanges)
      ctx.report.info(PART, `Allow-edit ranges on ${sheet.name} are kept and apply while the sheet is protected`)
    }
  }
  const workbookProtection = child(ctx.workbookDoc?.documentElement, 'workbookProtection')
  // Some writers emit an empty <workbookProtection/>: that protects nothing.
  const locks = attributesOf(workbookProtection)
  if (workbookProtection && (locks.lockStructure === '1' || locks.lockStructure === 'true' || locks.lockWindows === '1' || locks.lockWindows === 'true' || locks.lockRevision === '1')) {
    importExtras(ctx).workbook.protection = attributesOf(workbookProtection)
    ctx.report.info(PART, 'The workbook structure is protected; Review > Protect Workbook asks for the password set in Excel')
  }
}

interface UniverRangeRule { ranges?: Array<{ startRow: number; endRow: number; startColumn: number; endColumn: number }> ; subUnitId?: string }
interface UniverSheetRule { subUnitId?: string }

/** Sheets protected in the app (Univer's own worksheet and range protection), by sheet id. */
function univerProtection(ctx: { resources: Record<string, unknown> }): { sheets: Set<string>; ranges: Map<string, UniverRangeRule['ranges']> } {
  const sheets = new Set<string>()
  const ranges = new Map<string, NonNullable<UniverRangeRule['ranges']>>()
  const worksheet = ctx.resources[WORKSHEET_PROTECTION] as Record<string, UniverSheetRule[] | UniverSheetRule> | undefined
  for (const value of Object.values(worksheet ?? {})) {
    for (const rule of Array.isArray(value) ? value : [value]) if (rule?.subUnitId) sheets.add(rule.subUnitId)
  }
  const range = ctx.resources[RANGE_PROTECTION] as Record<string, UniverRangeRule[]> | undefined
  for (const [sheetId, rules] of Object.entries(range ?? {})) {
    for (const rule of rules ?? []) ranges.set(sheetId, [...(ranges.get(sheetId) ?? []), ...(rule.ranges ?? [])])
  }
  return { sheets, ranges }
}

/**
 * Before the cells are written: unlocks the cells that must stay editable on a
 * protected sheet, and hides formulas that were hidden.
 */
export function applyCellProtection(ws: ExcelJS.Worksheet, sheetId: string, resources: Record<string, unknown>, usedCells: Array<[number, number]>): void {
  const mine = appProtection(resources)
  const extras = mine
    ? { unlocked: mine.sheets?.[sheetId]?.unlocked, hiddenFormulas: mine.sheets?.[sheetId]?.hiddenFormulas }
    : (resources.SHEET_XLSX_EXTRAS_PLUGIN as { sheets?: Record<string, { unlocked?: string[]; hiddenFormulas?: string[] }> } | undefined)?.sheets?.[sheetId]
  const set = (r: number, c: number, change: Partial<ExcelJS.Protection>) => {
    const cell = ws.getCell(r + 1, c + 1)
    cell.protection = { ...(cell.protection ?? {}), ...change }
  }
  const each = (ranges: string[] | undefined, change: Partial<ExcelJS.Protection>) => {
    for (const text of ranges ?? []) {
      const area = parseArea(text)
      if (!area) continue
      for (let r = area.startRow; r <= Math.min(area.endRow, area.startRow + 10000); r++) {
        for (let c = area.startColumn; c <= Math.min(area.endColumn, area.startColumn + 1000); c++) set(r, c, change)
      }
    }
  }
  each(extras?.unlocked, { locked: false })
  each(extras?.hiddenFormulas, { hidden: true })
  // Univer range protection without an imported Excel protection: lock the ranges, unlock the rest.
  const { ranges } = univerProtection({ resources })
  const protectedRanges = ranges.get(sheetId)
  if (protectedRanges?.length && !extras?.unlocked?.length) {
    const inside = (r: number, c: number) => protectedRanges.some((range) => r >= range.startRow && r <= range.endRow && c >= range.startColumn && c <= range.endColumn)
    for (const [r, c] of usedCells) if (!inside(r, c)) set(r, c, { locked: false })
  }
}

export function exportProtection(ctx: ExportContext): void {
  const extras = exportExtras(ctx)
  const app = univerProtection(ctx)
  const mine = appProtection(ctx.resources)
  for (const sheet of ctx.sheets) {
    const own = mine?.sheets?.[sheet.id]
    const kept = mine ? { protection: own?.attrs ?? undefined, protectedRanges: protectedRangesXml(own?.ranges ?? []) || undefined } : extras.sheets[sheet.id]
    let attrs = kept?.protection
    if (!attrs && (app.sheets.has(sheet.id) || app.ranges.get(sheet.id)?.length)) {
      attrs = { sheet: '1', objects: '1', scenarios: '1' }
      if (app.ranges.get(sheet.id)?.length && !app.sheets.has(sheet.id)) {
        ctx.report.approximated(PART, `Protected ranges on ${sheet.name} were exported as a protected sheet in which only those ranges are locked (empty cells elsewhere are locked too in Excel)`)
      }
      ctx.report.info(PART, `${sheet.name} is exported as a protected sheet without a password (who may edit is not part of Excel's protection)`)
    }
    if (attrs) {
      const [el] = fragment(sheet.doc, xml('sheetProtection', attrs))
      insertOrdered(sheet.doc.documentElement, el, WORKSHEET_ORDER)
    }
    if (kept?.protectedRanges) {
      const [el] = fragment(sheet.doc, kept.protectedRanges)
      insertOrdered(sheet.doc.documentElement, el, WORKSHEET_ORDER)
    }
  }
  const bookProtection = mine ? mine.workbook : extras.workbook.protection
  if (bookProtection) {
    const [el] = fragment(ctx.workbookDoc, xml('workbookProtection', bookProtection))
    insertOrdered(ctx.workbookDoc.documentElement, el, WORKBOOK_ORDER)
  }
}
