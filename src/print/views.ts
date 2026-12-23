/**
 * Which view each sheet is in: Normal, Page Break Preview or Page Layout, as Excel keeps it: per
 * sheet, for as long as the workbook lives. It sits in the worksheet's own data
 * (`custom.pageView`, with Excel's names), like the zoom: saved in the .sheet file, written to and
 * read from xlsx (src/io/xlsx/view.ts), and changing it is no edit (nothing to undo, nothing sent
 * to others). Small and eager; what draws the views (breaks.ts, pagelayout/) is loaded when used.
 */
import type { FUniver } from '@univerjs/presets'
import { isDataSheetName } from '../bigsheet/registry'

export type SheetView = 'normal' | 'preview' | 'layout'
const NAMES = { preview: 'pageBreakPreview', layout: 'pageLayout' } as const

export class SheetViews {
  /** Sheets that were printed or previewed: normal view shows their breaks. */
  readonly shown = new Set<string>()
  /** View › Ruler, for every sheet in Page Layout. */
  ruler = true
  private readonly listeners = new Set<() => void>()

  constructor(private readonly api: FUniver) {}

  private config(unitId: string, sheetId?: string) {
    const book = this.api.getWorkbook(unitId)?.getWorkbook()
    return (sheetId ? book?.getSheetBySheetId(sheetId) : book?.getActiveSheet())?.getConfig() as { custom?: Record<string, unknown> } | undefined
  }

  /** The view of a sheet (the active one unless told otherwise). */
  view(unitId = this.api.getActiveWorkbook()?.getId(), sheetId?: string): SheetView {
    const name = unitId && this.config(unitId, sheetId)?.custom?.pageView
    return name === NAMES.layout ? 'layout' : name === NAMES.preview ? 'preview' : 'normal'
  }

  setView(view: SheetView, unitId = this.api.getActiveWorkbook()?.getId()): void {
    const config = unitId && this.config(unitId)
    if (!config || this.view(unitId) === view) return
    if (view === 'layout' && isDataSheetName(this.api.getWorkbook(unitId!)!.getActiveSheet().getSheetName())) return void this.api.showMessage({ content: 'A data sheet has no Page Layout view.' })
    const { pageView: _old, ...rest } = config.custom ?? {}
    config.custom = view === 'normal' ? rest : { ...rest, pageView: NAMES[view] }
    if (!Object.keys(config.custom).length) delete config.custom
    this.emit()
  }

  setRuler(on: boolean): void {
    this.ruler = on
    this.emit()
  }

  markShown(unitId: string, sheetId: string): void {
    this.shown.add(`${unitId}|${sheetId}`)
    this.emit()
  }

  subscribe(listener: () => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(): void {
    for (const listener of [...this.listeners]) listener()
  }
}
