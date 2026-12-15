/**
 * What every integrity rule gets: the workbook view, sheet lookups, lazily read layouts,
 * reference resolution and a way to report a finding. Pure.
 */
import { columnLabel, quoteSheet } from '../../audit/formula/parse'
import { type Area, areaOf, type SheetIds } from './refs'
import { layouts, type SheetLayout } from './structure'
import type { IntegrityCell, IntegrityCellRef, IntegrityFix, IntegrityRuleId, IntegritySheet, IntegrityWorkbook } from './types'

export interface RawFinding {
  rule: IntegrityRuleId
  /** Lower than the rule's severity (e.g. a typed total that still ties). */
  minor?: boolean
  sheetId: string
  row: number
  column: number
  cells?: IntegrityCellRef[]
  message: string
  fix?: IntegrityFix
}

export interface RuleContext {
  workbook: IntegrityWorkbook
  sheet(id: string): IntegritySheet | null
  sheetIdOf(sheetId: string): SheetIds
  layout(sheetId: string): SheetLayout | null
  cell(sheetId: string, row: number, column: number): IntegrityCell | null
  /** Resolves a reference's text as read from a formula on `fromSheet`. */
  area(text: string, fromSheet: string): Area | null
  /** `Sheet1!B5` (sheet left out when it is `fromSheet`). */
  address(cell: IntegrityCellRef, fromSheet?: string): string
  /** The label of a row, quoted, or the address when it has none. */
  labelOf(sheetId: string, row: number): string | null
  add(finding: RawFinding): void
}

export function createContext(workbook: IntegrityWorkbook, add: (finding: RawFinding) => void): RuleContext {
  const byId = new Map(workbook.sheets.map((s) => [s.id, s]))
  const byName = new Map(workbook.sheets.map((s) => [s.name.toLowerCase(), s.id]))
  const layoutOf = layouts(workbook)
  const resolvers = new Map<string, SheetIds>()
  const sheetIdOf = (from: string): SheetIds => {
    let resolve = resolvers.get(from)
    if (!resolve) {
      resolve = (name) => (name === undefined ? from : byName.get(name.toLowerCase()) ?? null)
      resolvers.set(from, resolve)
    }
    return resolve
  }
  const limits = (sheetId: string) => {
    const sheet = byId.get(sheetId)
    return sheet ? { lastRow: sheet.lastRow, lastColumn: sheet.lastColumn } : null
  }
  return {
    workbook,
    sheet: (id) => byId.get(id) ?? null,
    sheetIdOf,
    layout: layoutOf,
    cell: (sheetId, row, column) => byId.get(sheetId)?.cell(row, column) ?? null,
    area: (text, from) => areaOf(text, sheetIdOf(from), limits),
    address: (cell, from) => {
      const a1 = `${columnLabel(cell.column)}${cell.row + 1}`
      if (cell.sheetId === from) return a1
      const name = byId.get(cell.sheetId)?.name
      return name ? `${quoteSheet(name)}!${a1}` : a1
    },
    labelOf: (sheetId, row) => layoutOf(sheetId)?.rows.get(row)?.label ?? null,
    add,
  }
}

/** Numbers as a model shows them: 1,250 / 0.25 / -3.5. */
export function show(value: number): string {
  if (!Number.isFinite(value)) return String(value)
  const rounded = Math.abs(value) >= 100 ? Math.round(value) : Math.round(value * 100) / 100
  return rounded.toLocaleString('en-US', { maximumFractionDigits: 2 })
}

export const quote = (label: string | null): string => (label ? `"${label.length > 40 ? `${label.slice(0, 39)}…` : label}"` : 'this row')

export const numeric = (cell: IntegrityCell | null): number | null => (cell && typeof cell.v === 'number' && Number.isFinite(cell.v) ? cell.v : null)
