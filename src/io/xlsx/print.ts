import type { ExportContext, ImportContext } from './context'
import { quoteSheetName, splitSheetRef } from './context'
import { PRINT_RESOURCE } from './extras'
import { addExportName, readDefinedNames } from './names'
import { absoluteArea, parseArea } from './ranges'
import { attr, boolAttr, child, children, fragment, insertOrdered, numAttr, text, WORKSHEET_ORDER, xml, xmlText } from './xml'

/**
 * Print settings: page setup, margins, headers and footers, print area and titles,
 * gridline/heading flags, centring, manual page breaks.
 *
 * Univer has no print model, so they live in this app's SHEET_PRINT_SETTINGS_PLUGIN
 * resource (owned and edited by src/print/store.ts), in this typed shape:
 * `{ version: 1, sheets: { [sheetId]: PrintSettings } }`.
 */

const PART = 'Print settings'

export interface PrintSettings {
  orientation?: 'portrait' | 'landscape'
  /** Excel paper size code (1 Letter, 9 A4, ...). */
  paperSize?: number
  /** Percentage. */
  scale?: number
  /** Fit to `fitToWidth` x `fitToHeight` pages (0 = automatic in that direction). */
  fitToPage?: boolean
  fitToWidth?: number
  fitToHeight?: number
  firstPageNumber?: number
  pageOrder?: 'downThenOver' | 'overThenDown'
  blackAndWhite?: boolean
  draft?: boolean
  /** Inches. */
  margins?: { left: number; right: number; top: number; bottom: number; header: number; footer: number }
  /** Excel header/footer codes (&L &C &R &P &N &D ...), as written. */
  headerFooter?: {
    oddHeader?: string; oddFooter?: string; evenHeader?: string; evenFooter?: string; firstHeader?: string; firstFooter?: string
    differentOddEven?: boolean; differentFirst?: boolean; scaleWithDoc?: boolean; alignWithMargins?: boolean
  }
  /** Print areas, as A1 ranges on this sheet. */
  printArea?: string[]
  /** Rows (e.g. "1:2") and columns (e.g. "A:A") repeated on every page. */
  printTitles?: { rows?: string; columns?: string }
  gridLines?: boolean
  headings?: boolean
  horizontalCentered?: boolean
  verticalCentered?: boolean
  /** Manual breaks: the 1-based row (column) after which a new page starts. */
  rowBreaks?: number[]
  colBreaks?: number[]
}

export interface PrintResource {
  version: 1
  sheets: Record<string, PrintSettings>
}

function areasOf(formula: string): Array<{ sheet: string | null; ref: string }> {
  return formula.split(',').map((part) => splitSheetRef(part.trim())).filter((part) => part.ref)
}

export function importPrint(ctx: ImportContext): void {
  const out: PrintResource = { version: 1, sheets: {} }
  const names = readDefinedNames(ctx.workbookDoc)
  for (const sheet of ctx.sheets) {
    const root = sheet.doc?.documentElement
    if (!root) continue
    const settings: PrintSettings = {}
    const setup = child(root, 'pageSetup')
    if (setup) {
      const orientation = attr(setup, 'orientation')
      // Portrait is the default (and what writers such as ExcelJS always state).
      if (orientation === 'landscape') settings.orientation = orientation
      const paper = numAttr(setup, 'paperSize')
      if (paper) settings.paperSize = paper
      const scale = numAttr(setup, 'scale')
      if (scale && scale !== 100) settings.scale = scale
      const first = numAttr(setup, 'firstPageNumber')
      if (first !== null && boolAttr(setup, 'useFirstPageNumber')) settings.firstPageNumber = first
      if (attr(setup, 'pageOrder') === 'overThenDown') settings.pageOrder = 'overThenDown'
      if (boolAttr(setup, 'blackAndWhite')) settings.blackAndWhite = true
      if (boolAttr(setup, 'draft')) settings.draft = true
    }
    if (boolAttr(child(child(root, 'sheetPr'), 'pageSetUpPr'), 'fitToPage')) {
      settings.fitToPage = true
      settings.fitToWidth = numAttr(setup, 'fitToWidth') ?? 1
      settings.fitToHeight = numAttr(setup, 'fitToHeight') ?? 1
    }
    const margins = child(root, 'pageMargins')
    if (margins) {
      const m = (name: string, fallback: number) => numAttr(margins, name) ?? fallback
      settings.margins = { left: m('left', 0.7), right: m('right', 0.7), top: m('top', 0.75), bottom: m('bottom', 0.75), header: m('header', 0.3), footer: m('footer', 0.3) }
    }
    const hf = child(root, 'headerFooter')
    if (hf) {
      const headerFooter: NonNullable<PrintSettings['headerFooter']> = {}
      for (const key of ['oddHeader', 'oddFooter', 'evenHeader', 'evenFooter', 'firstHeader', 'firstFooter'] as const) {
        const value = text(child(hf, key))
        if (value) headerFooter[key] = value
      }
      if (boolAttr(hf, 'differentOddEven')) headerFooter.differentOddEven = true
      if (boolAttr(hf, 'differentFirst')) headerFooter.differentFirst = true
      if (!boolAttr(hf, 'scaleWithDoc', true)) headerFooter.scaleWithDoc = false
      if (!boolAttr(hf, 'alignWithMargins', true)) headerFooter.alignWithMargins = false
      if (Object.keys(headerFooter).length) settings.headerFooter = headerFooter
      if (/&G/.test(Object.values(headerFooter).join(''))) ctx.report.dropped(PART, `Pictures in the header or footer of ${sheet.name} were left out`)
    }
    const options = child(root, 'printOptions')
    if (boolAttr(options, 'gridLines')) settings.gridLines = true
    if (boolAttr(options, 'headings')) settings.headings = true
    if (boolAttr(options, 'horizontalCentered')) settings.horizontalCentered = true
    if (boolAttr(options, 'verticalCentered')) settings.verticalCentered = true
    const breaks = (name: string) => children(child(root, name), 'brk').filter((brk) => boolAttr(brk, 'man', true)).map((brk) => numAttr(brk, 'id') ?? 0).filter((id) => id > 0)
    const rowBreaks = breaks('rowBreaks')
    const colBreaks = breaks('colBreaks')
    if (rowBreaks.length) settings.rowBreaks = rowBreaks
    if (colBreaks.length) settings.colBreaks = colBreaks

    for (const name of names.filter((item) => item.localSheetId === sheet.index)) {
      if (name.name === '_xlnm.Print_Area') {
        settings.printArea = areasOf(name.formula).map((area) => area.ref.replace(/\$/g, ''))
      } else if (name.name === '_xlnm.Print_Titles') {
        for (const area of areasOf(name.formula)) {
          const ref = area.ref.replace(/\$/g, '')
          if (/^\d+:\d+$/.test(ref)) settings.printTitles = { ...settings.printTitles, rows: ref }
          else if (/^[A-Z]+:[A-Z]+$/i.test(ref)) settings.printTitles = { ...settings.printTitles, columns: ref.toUpperCase() }
        }
      }
    }
    // Only what differs from a blank sheet counts as "settings".
    // Margins count only when they are not Excel's "Normal" ones, which most writers state on every sheet.
    const m = settings.margins
    const customMargins = !!m && (m.left !== 0.7 || m.right !== 0.7 || m.top !== 0.75 || m.bottom !== 0.75 || m.header !== 0.3 || m.footer !== 0.3)
    const defaults = !settings.orientation && !settings.paperSize && !settings.scale && !settings.fitToPage && !settings.headerFooter && !settings.printArea && !settings.printTitles
      && !settings.gridLines && !settings.headings && !settings.rowBreaks && !settings.colBreaks && !settings.horizontalCentered && !settings.verticalCentered
      && !customMargins && settings.firstPageNumber === undefined && !settings.pageOrder && !settings.blackAndWhite && !settings.draft
    if (!defaults) out.sheets[sheet.id] = settings
  }
  if (Object.keys(out.sheets).length) {
    ctx.resources[PRINT_RESOURCE] = out
    ctx.report.info(PART, 'Page setup, margins, headers/footers, print areas and page breaks were read; they are used by Print and kept for export')
  }
}

export function exportPrint(ctx: ExportContext): void {
  const stored = ctx.resources[PRINT_RESOURCE] as Partial<PrintResource> | undefined
  for (const sheet of ctx.sheets) {
    const settings = stored?.sheets?.[sheet.id]
    if (!settings) continue
    const root = sheet.doc.documentElement
    const place = (markup: string) => {
      const [el] = fragment(sheet.doc, markup)
      insertOrdered(root, el, WORKSHEET_ORDER)
    }
    if (settings.gridLines || settings.headings || settings.horizontalCentered || settings.verticalCentered) {
      place(xml('printOptions', {
        horizontalCentered: settings.horizontalCentered ? 1 : undefined,
        verticalCentered: settings.verticalCentered ? 1 : undefined,
        headings: settings.headings ? 1 : undefined,
        gridLines: settings.gridLines ? 1 : undefined,
      }))
    }
    const m = settings.margins ?? { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 }
    place(xml('pageMargins', m))
    place(xml('pageSetup', {
      paperSize: settings.paperSize,
      scale: settings.scale,
      firstPageNumber: settings.firstPageNumber,
      fitToWidth: settings.fitToPage ? settings.fitToWidth ?? 1 : undefined,
      fitToHeight: settings.fitToPage ? settings.fitToHeight ?? 1 : undefined,
      pageOrder: settings.pageOrder,
      orientation: settings.orientation,
      blackAndWhite: settings.blackAndWhite ? 1 : undefined,
      draft: settings.draft ? 1 : undefined,
      useFirstPageNumber: settings.firstPageNumber !== undefined ? 1 : undefined,
    }))
    const hf = settings.headerFooter
    if (hf) {
      place(xml('headerFooter', {
        differentOddEven: hf.differentOddEven ? 1 : undefined,
        differentFirst: hf.differentFirst ? 1 : undefined,
        scaleWithDoc: hf.scaleWithDoc === false ? 0 : undefined,
        alignWithMargins: hf.alignWithMargins === false ? 0 : undefined,
      }, ...(['oddHeader', 'oddFooter', 'evenHeader', 'evenFooter', 'firstHeader', 'firstFooter'] as const).map((key) => (hf[key] ? xmlText(key, hf[key]!) : ''))))
    }
    const breaks = (tag: string, ids: number[] | undefined, max: number) => {
      if (!ids?.length) return
      place(xml(tag, { count: ids.length, manualBreakCount: ids.length }, ...ids.map((id) => xml('brk', { id, max, man: 1 }))))
    }
    breaks('rowBreaks', settings.rowBreaks, 16383)
    breaks('colBreaks', settings.colBreaks, 1048575)
    if (settings.fitToPage) {
      let sheetPr = child(root, 'sheetPr')
      if (!sheetPr) {
        ;[sheetPr] = fragment(sheet.doc, '<sheetPr/>')
        insertOrdered(root, sheetPr, WORKSHEET_ORDER)
      }
      let fit = child(sheetPr, 'pageSetUpPr')
      if (!fit) {
        ;[fit] = fragment(sheet.doc, '<pageSetUpPr/>')
        sheetPr.appendChild(fit)
      }
      fit.setAttribute('fitToPage', '1')
    }
    const prefix = `${quoteSheetName(sheet.name)}!`
    if (settings.printArea?.length) {
      const areas = settings.printArea.map((area) => parseArea(area)).filter((area) => area !== null)
      if (areas.length) addExportName(ctx, { name: '_xlnm.Print_Area', localSheetId: sheet.index, formula: areas.map((area) => `${prefix}${absoluteArea(area!)}`).join(',') })
    }
    const titles = settings.printTitles
    if (titles?.rows || titles?.columns) {
      const parts = [
        titles.columns ? `${prefix}${titles.columns.replace(/^([A-Z]+):([A-Z]+)$/i, '$$$1:$$$2')}` : '',
        titles.rows ? `${prefix}${titles.rows.replace(/^(\d+):(\d+)$/, '$$$1:$$$2')}` : '',
      ].filter(Boolean)
      addExportName(ctx, { name: '_xlnm.Print_Titles', localSheetId: sheet.index, formula: parts.join(',') })
    }
  }
}
