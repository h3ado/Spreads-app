import type { ExportContext, ImportContext } from './context'
import { attributesOf, exportExtras, importExtras, sheetExtras } from './extras'
import { REL } from './package'
import { attr, boolAttr, child, children, fragment, insertOrdered, numAttr, path, val, WORKBOOK_ORDER } from './xml'

/**
 * Workbook view, theme and calculation settings.
 *
 * - Page Layout and Page Break Preview are the sheet's `custom.pageView` (src/print/views.ts).
 * - Zoom, headings and right-to-left map to Univer's sheet fields (zoomRatio,
 *   rowHeader/columnHeader.hidden, rightToLeft); gridlines are handled with the cells.
 * - The active sheet and each sheet's selected cell are kept in the extras resource
 *   (Univer's snapshot has no field for them) and written back; on export the sheet
 *   active in the app wins.
 * - The theme part is kept as it was, so theme-coloured cells added later in Excel
 *   use the same palette (imported cells already show the file's real colours).
 * - Calculation: manual/automatic is the audit feature's setting (SHEET_AUDIT_PLUGIN
 *   `calculation`); iteration is Univer's `calculationSettings`. The R1C1 flag and
 *   other <calcPr> attributes are kept.
 */

const PART = 'Workbook view'
const AUDIT_RESOURCE = 'SHEET_AUDIT_PLUGIN'
/** src/xl/flags.ts (named here so the converter does not import the ribbon code). */
const FLAGS_RESOURCE = 'SHEET_XL_FLAGS_PLUGIN'

export async function importView(ctx: ImportContext, themeXml: string | null, defaultFont: { name: string; size: number } | null): Promise<void> {
  const root = ctx.workbookDoc?.documentElement
  const extras = importExtras(ctx)
  const view = child(path(root, 'bookViews'), 'workbookView')
  const activeTab = numAttr(view, 'activeTab')
  if (activeTab) extras.workbook.activeTab = activeTab
  // Review › Always Open Read-Only (src/xl/flags.ts): Excel's "read-only recommended".
  if (boolAttr(child(root, 'fileSharing'), 'readOnlyRecommended')) ctx.resources[FLAGS_RESOURCE] = { version: 1, readOnlyRecommended: true }
  if (themeXml) extras.workbook.themeXml = themeXml
  if (defaultFont) extras.workbook.defaultFont = defaultFont
  // The code name ties VBA modules to the workbook; nothing else in <workbookPr> needs keeping.
  const codeName = attr(child(root, 'workbookPr'), 'codeName')
  if (codeName) extras.workbook.workbookPr = { codeName }
  if (ctx.date1904) ctx.report.info(PART, 'The file uses the 1904 date system; dates were converted to the 1900 system this app uses (they show the same dates)')

  for (const sheet of ctx.sheets) {
    const sheetView = child(child(sheet.doc?.documentElement, 'sheetViews'), 'sheetView')
    if (!sheetView) continue
    const zoom = numAttr(sheetView, 'zoomScale')
    if (zoom && zoom !== 100) sheet.data.zoomRatio = Math.min(4, Math.max(0.1, zoom / 100))
    if (!boolAttr(sheetView, 'showRowColHeaders', true)) {
      sheet.data.rowHeader = { width: 46, hidden: 1 }
      sheet.data.columnHeader = { height: 20, hidden: 1 }
    }
    if (boolAttr(sheetView, 'rightToLeft')) sheet.data.rightToLeft = 1
    const selection = children(sheetView, 'selection').pop()
    const viewExtras: NonNullable<ReturnType<typeof sheetExtras>['view']> = {}
    if (selection && (attr(selection, 'activeCell') ?? 'A1') !== 'A1') {
      viewExtras.activeCell = attr(selection, 'activeCell') ?? undefined
      viewExtras.selection = attr(selection, 'sqref') ?? undefined
    }
    if (!boolAttr(sheetView, 'showZeros', true)) {
      viewExtras.showZeros = false
      ctx.report.approximated(PART, `${sheet.name} hides zero values in Excel; this app shows them`)
    }
    if (boolAttr(sheetView, 'showFormulas')) viewExtras.showFormulas = true
    // Page Layout and Page Break Preview: kept with the sheet under Excel's names (src/print/views.ts).
    const pageView = attr(sheetView, 'view')
    if (pageView === 'pageLayout' || pageView === 'pageBreakPreview') sheet.data.custom = { ...sheet.data.custom, pageView }
    if (Object.keys(viewExtras).length) sheetExtras(ctx, sheet.id).view = viewExtras
  }

  const calcPr = child(root, 'calcPr')
  if (calcPr) {
    const attrs = attributesOf(calcPr)
    if (attrs.refMode === 'R1C1') {
      extras.workbook.r1c1 = true
      ctx.report.approximated(PART, 'The file uses R1C1 reference style; formulas are shown in A1 style (R1C1 is kept for export)')
    }
    extras.workbook.calcPr = attrs
    if (attrs.calcMode === 'manual') {
      ctx.resources[AUDIT_RESOURCE] = { ...(ctx.resources[AUDIT_RESOURCE] as object ?? {}), calculation: 'manual' }
      ctx.report.info(PART, 'Calculation is set to manual, as in the file')
    }
    if (boolAttr(calcPr, 'iterate')) {
      ctx.workbook.calculationSettings = {
        iterativeCalculation: true,
        maxIterations: numAttr(calcPr, 'iterateCount') ?? 100,
        maxChange: numAttr(calcPr, 'iterateDelta') ?? 0.001,
      } as never
    }
  }
  if (activeTab) ctx.report.info(PART, 'The file opens on its first sheet here; the active sheet is kept for export')
}

/** Default font of the file (the Normal style's font). */
export async function readDefaultFont(ctx: { pkg: ImportContext['pkg']; workbookPath: string }): Promise<{ name: string; size: number } | null> {
  const rel = (await ctx.pkg.relsOfType(ctx.workbookPath, REL.styles))[0]
  const doc = rel ? await ctx.pkg.xml(rel.target) : null
  const font = child(child(doc?.documentElement, 'fonts'), 'font')
  const name = val(child(font, 'name'))
  const size = Number(val(child(font, 'sz')) ?? 11)
  return name ? { name, size } : null
}

export async function exportView(ctx: ExportContext, activeSheetId: string | undefined): Promise<void> {
  const extras = exportExtras(ctx)
  const root = ctx.workbookDoc.documentElement
  if ((ctx.resources[FLAGS_RESOURCE] as { readOnlyRecommended?: boolean } | undefined)?.readOnlyRecommended) {
    let sharing = child(root, 'fileSharing')
    if (!sharing) {
      ;[sharing] = fragment(ctx.workbookDoc, '<fileSharing/>')
      insertOrdered(root, sharing, WORKBOOK_ORDER)
    }
    sharing.setAttribute('readOnlyRecommended', '1')
  } else child(root, 'fileSharing')?.removeAttribute('readOnlyRecommended')
  // Active sheet: the one active in the app, else the one the file had.
  const active = activeSheetId ? ctx.sheets.findIndex((sheet) => sheet.id === activeSheetId) : extras.workbook.activeTab ?? 0
  if (active > 0) {
    let views = child(root, 'bookViews')
    if (!views) {
      ;[views] = fragment(ctx.workbookDoc, '<bookViews><workbookView/></bookViews>')
      insertOrdered(root, views, WORKBOOK_ORDER)
    }
    let view = child(views, 'workbookView')
    if (!view) {
      ;[view] = fragment(ctx.workbookDoc, '<workbookView/>')
      views.appendChild(view)
    }
    view.setAttribute('activeTab', String(active))
  }
  for (const [index, sheet] of ctx.sheets.entries()) {
    const sheetView = child(child(sheet.doc.documentElement, 'sheetViews'), 'sheetView')
    if (!sheetView) continue
    // Only the active sheet may be selected, or Excel groups the sheets.
    if (index === Math.max(0, active)) sheetView.setAttribute('tabSelected', '1')
    else sheetView.removeAttribute('tabSelected')
    const zoom = sheet.data.zoomRatio
    if (zoom && zoom !== 1) sheetView.setAttribute('zoomScale', String(Math.round(zoom * 100)))
    if (sheet.data.rowHeader?.hidden || sheet.data.columnHeader?.hidden) sheetView.setAttribute('showRowColHeaders', '0')
    if (sheet.data.rightToLeft) sheetView.setAttribute('rightToLeft', '1')
    const pageView = sheet.data.custom?.pageView
    if (pageView === 'pageLayout' || pageView === 'pageBreakPreview') sheetView.setAttribute('view', pageView)
    const kept = extras.sheets[sheet.id]?.view
    if (kept?.showZeros === false) sheetView.setAttribute('showZeros', '0')
    if (kept?.activeCell) {
      for (const old of children(sheetView, 'selection')) sheetView.removeChild(old)
      const frozen = child(sheetView, 'pane')
      const pane = frozen ? attr(frozen, 'activePane') ?? 'bottomRight' : null
      const [selection] = fragment(sheet.doc, `<selection${pane ? ` pane="${pane}"` : ''} activeCell="${kept.activeCell}" sqref="${kept.selection ?? kept.activeCell}"/>`)
      sheetView.appendChild(selection)
    }
  }

  // Theme: the file's own, when the workbook came from one.
  if (extras.workbook.themeXml) {
    const rel = (await ctx.pkg.relsOfType(ctx.workbookPath, REL.theme))[0]
    if (rel) ctx.pkg.setText(rel.target, extras.workbook.themeXml)
  }
  // Default font.
  const font = extras.workbook.defaultFont
  if (font) {
    const rel = (await ctx.pkg.relsOfType(ctx.workbookPath, REL.styles))[0]
    const doc = rel ? await ctx.pkg.xml(rel.target) : null
    const first = child(child(doc?.documentElement, 'fonts'), 'font')
    child(first, 'name')?.setAttribute('val', font.name)
    child(first, 'sz')?.setAttribute('val', String(font.size))
  }

  // Calculation.
  const audit = ctx.resources[AUDIT_RESOURCE] as { calculation?: string } | undefined
  const settings = ctx.data.calculationSettings as { iterativeCalculation?: boolean; maxIterations?: number; maxChange?: number } | undefined
  const attrs: Record<string, string> = {}
  for (const [key, value] of Object.entries(extras.workbook.calcPr ?? {})) {
    if (!['calcMode', 'iterate', 'iterateCount', 'iterateDelta', 'refMode'].includes(key)) attrs[key] = value
  }
  if (audit?.calculation === 'manual') attrs.calcMode = 'manual'
  if (extras.workbook.r1c1) attrs.refMode = 'R1C1'
  if (settings?.iterativeCalculation) {
    attrs.iterate = '1'
    attrs.iterateCount = String(settings.maxIterations ?? 100)
    attrs.iterateDelta = String(settings.maxChange ?? 0.001)
  }
  if (Object.keys(attrs).length) {
    const existing = child(root, 'calcPr')
    const merged = { ...attributesOf(existing), ...attrs }
    const [el] = fragment(ctx.workbookDoc, `<calcPr${Object.entries(merged).map(([k, v]) => ` ${k}="${v}"`).join('')}/>`)
    insertOrdered(root, el, WORKBOOK_ORDER)
  }
}
