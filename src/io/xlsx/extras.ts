import type { ExportContext, ImportContext } from './context'

/**
 * Excel settings this app has no feature for yet, kept with the workbook so that a
 * file opened here and exported again does not lose them: print settings, sheet
 * and workbook protection (hashes only, never passwords), filter criteria Univer
 * cannot apply, sort state, view settings, the theme, calculation flags, and so on.
 *
 * Two plugin resources hold them, so they survive Save/Open as .sheet:
 * - SHEET_PRINT_SETTINGS_PLUGIN: print settings per sheet (see print.ts); registered
 *   and edited by the Print feature (src/print/store.ts).
 * - SHEET_XLSX_EXTRAS_PLUGIN: everything else, per sheet and per workbook
 *   (registered by src/io/print-settings.ts).
 */

export const PRINT_RESOURCE = 'SHEET_PRINT_SETTINGS_PLUGIN' as const
export const EXTRAS_RESOURCE = 'SHEET_XLSX_EXTRAS_PLUGIN' as const

export interface SheetExtras {
  /** Filter columns Univer cannot apply (top 10, dynamic, icon, date groups), as XML, for the filter range `ref`. */
  filter?: { ref: string; columns: Record<number, string> }
  /** <sortState> of the AutoFilter, as XML. */
  sortState?: string
  /** <sheetProtection> attributes, hashes included. */
  protection?: Record<string, string>
  /** Unlocked / formula-hidden cells, as A1 ranges, for protected sheets. */
  unlocked?: string[]
  hiddenFormulas?: string[]
  /** <protectedRanges> (allow-edit ranges), as XML. */
  protectedRanges?: string
  /** Sheet view details Univer has no setting for. */
  view?: { selection?: string; activeCell?: string; showRowColHeaders?: boolean; showZeros?: boolean; rightToLeft?: boolean; tabSelected?: boolean; showFormulas?: boolean; zoom?: number }
  /** Scenarios of this sheet as XML (Excel's <scenarios>), when the what-if feature had none to write. */
  scenarios?: string
  /** <sheetPr codeName>: ties the sheet to its VBA document module (kept for .xlsm). */
  codeName?: string
}

export interface WorkbookExtras {
  /** <workbookProtection> attributes, hashes included. */
  protection?: Record<string, string>
  /** The file's theme part, so an export writes the same theme. */
  themeXml?: string
  /** <calcPr> attributes this app has no setting for (fullCalcOnLoad, calcId, ...). */
  calcPr?: Record<string, string>
  /** R1C1 reference style. */
  r1c1?: boolean
  /** Index of the active sheet. */
  activeTab?: number
  /** <workbookPr> attributes (date1904, codeName, ...). */
  workbookPr?: Record<string, string>
  /** vbaProject.bin as base64, kept only to write back into an .xlsm export. */
  vbaProject?: string
  /** The default (Normal style) font. */
  defaultFont?: { name: string; size: number }
}

export interface Extras {
  version: 1
  sheets: Record<string, SheetExtras>
  workbook: WorkbookExtras
}

export function emptyExtras(): Extras {
  return { version: 1, sheets: {}, workbook: {} }
}

/** The extras being built during an import (created on first use). */
export function importExtras(ctx: ImportContext): Extras {
  let extras = ctx.resources[EXTRAS_RESOURCE] as Extras | undefined
  if (!extras) {
    extras = emptyExtras()
    ctx.resources[EXTRAS_RESOURCE] = extras
  }
  return extras
}

export function sheetExtras(ctx: ImportContext, sheetId: string): SheetExtras {
  const extras = importExtras(ctx)
  return (extras.sheets[sheetId] ??= {})
}

/** The extras stored in a workbook being exported (empty when there are none). */
export function exportExtras(ctx: ExportContext): Extras {
  const raw = ctx.resources[EXTRAS_RESOURCE] as Partial<Extras> | undefined
  return { version: 1, sheets: raw?.sheets ?? {}, workbook: raw?.workbook ?? {} }
}

/** Element attributes as a plain object. */
export function attributesOf(el: Element | null | undefined): Record<string, string> {
  const out: Record<string, string> = {}
  if (!el) return out
  for (let i = 0; i < el.attributes.length; i++) {
    const a = el.attributes[i]
    if (!a.name.startsWith('xmlns')) out[a.name] = a.value
  }
  return out
}
