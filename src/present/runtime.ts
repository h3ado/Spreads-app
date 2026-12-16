/**
 * Presentation output, browser side (lazy chunk loaded by `index.ts` on first use):
 * reading the selection as a table and as a picture, chart pictures, saving .pptx,
 * .docx and board-pack PDFs, and the export dialogs.
 */
import type { FUniver, Injector, Univer, Workbook } from '@univerjs/presets'
import { createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { saveFileAs } from '../app/files'
import { getController as getChartController, loadCharts } from '../charts/current'
import { rangeName } from '../io/a1'
import { clipToUsed, type CellRect, readTable } from '../io/tables-live'
import type { NotebookSnapshot } from '../notebook/export'
import { boardPackPages, type BoardPackOptions } from './boardpack'
import { officeTableHtml, tableTsv } from './clipboard'
import { buildDocx } from './docx'
import { dataUrlBytes, notebookDocument, type PDocument, pngSize, type PTable, tableFromCells } from './model'
import { layoutPng, rangeLayout } from './picture'
import { buildPptx } from './pptx'
import { getNotebookSource } from './sources'
import { BoardPackDialog, type BoardPackChoice, ExportDialog, type ExportChoice } from './ui/PresentDialog'

type Engine = { univer: Univer; univerAPI: FUniver }

export interface Flavours {
  html?: string
  text?: string
  png?: Uint8Array | null
}

const fileName = (text: string) => text.replace(/[\\/:*?"<>|\u0000-\u001f]+/g, ' ').trim().slice(0, 120) || 'Export'

export class PresentRuntime {
  private host: HTMLElement | null = null
  private root: Root | null = null

  constructor(private readonly engine: Engine) {}

  private get api(): FUniver {
    return this.engine.univerAPI
  }

  private get injector(): Injector {
    return this.engine.univer.__getInjector()
  }

  /** The active sheet's selection clipped to its used part. */
  private selection(): { workbook: Workbook; sheetName: string; rect: CellRect; label: string } {
    const fWorkbook = this.api.getActiveWorkbook()
    const fSheet = fWorkbook?.getActiveSheet()
    const range = fWorkbook?.getActiveRange()?.getRange()
    if (!fWorkbook || !fSheet || !range) throw new Error('Select the cells first.')
    const rect = clipToUsed(fSheet.getSheet(), range)
    if (!rect) throw new Error('The selection is empty.')
    return { workbook: fWorkbook.getWorkbook(), sheetName: fSheet.getSheetName(), rect, label: rangeName(rect) }
  }

  /** The selection as a table of displayed text, with the sheet's column widths. */
  selectionTable(): { table: PTable; title: string } {
    const { workbook, sheetName, rect, label } = this.selection()
    const sheet = workbook.getActiveSheet()
    const widths: number[] = []
    for (let c = rect.startColumn; c <= rect.endColumn; c++) if (sheet.getColVisible(c)) widths.push(sheet.getColumnWidth(c) * 0.75)
    return { table: tableFromCells(readTable(sheet, rect), widths), title: `${sheetName} ${label}` }
  }

  async selectionPicture(): Promise<Uint8Array | null> {
    const { workbook, rect } = this.selection()
    return layoutPng(rangeLayout(this.injector, workbook, workbook.getActiveSheet(), rect), 2)
  }

  /** Flavours of "Copy as › Table for PowerPoint/Word" (HTML, TSV, PNG) or "Picture" (PNG). */
  async copyFlavours(kind: 'table' | 'picture'): Promise<Flavours> {
    if (kind === 'picture') return { png: await this.selectionPicture() }
    const { table } = this.selectionTable()
    return { html: officeTableHtml(table), text: tableTsv(table), png: await this.selectionPicture().catch(() => null) }
  }

  async chartPicture(chartId: string): Promise<Flavours> {
    const charts = await loadCharts()
    const url = charts?.pngDataUrl(chartId) ?? null
    const png = dataUrlBytes(url)
    if (!png) throw new Error('The chart is not on screen; scroll to it and try again.')
    return { png }
  }

  // ------------------------------------------------------------ documents

  private chartDocument(chartId: string): PDocument {
    const charts = getChartController()
    const chart = charts?.find(chartId)
    const png = dataUrlBytes(charts?.pngDataUrl(chartId))
    if (!chart || !png) throw new Error('The chart is not on screen; scroll to it and try again.')
    const size = pngSize(png) ?? { width: 1200, height: 800 }
    const title = chart.spec.title || 'Chart'
    return { title, date: new Date(), sections: [{ title, blocks: [{ type: 'image', png, width: size.width / 2 * 0.75, height: size.height / 2 * 0.75, alt: `Chart: ${title}` }] }] }
  }

  private selectionDocument(): PDocument {
    const { table, title } = this.selectionTable()
    return { title, date: new Date(), sections: [{ title, blocks: [{ type: 'table', table }] }] }
  }

  async save(kind: 'pptx' | 'docx', doc: PDocument, options: { cover?: boolean; boardPack?: boolean; confidential?: boolean } = {}): Promise<string | null> {
    const bytes = kind === 'pptx' ? await buildPptx(doc, { cover: options.cover }) : await buildDocx(doc, { boardPack: options.boardPack, confidential: options.confidential })
    const saved = await saveFileAs(fileName(doc.title), bytes, kind)
    return saved?.name ?? null
  }

  async exportChoice(kind: 'pptx' | 'docx', choice: ExportChoice): Promise<string | null> {
    if (choice.type === 'selection') return this.save(kind, this.selectionDocument())
    if (choice.type === 'chart') return this.save(kind, this.chartDocument(choice.id))
    const snapshot = await getNotebookSource()?.snapshot(choice.id)
    if (!snapshot) throw new Error('That notebook is no longer in this workbook.')
    return this.exportNotebook(kind, snapshot)
  }

  exportNotebook(kind: 'pptx' | 'docx', snapshot: NotebookSnapshot): Promise<string | null> {
    return this.save(kind, notebookDocument(snapshot), { cover: true })
  }

  async boardPack(snapshot: NotebookSnapshot, choice: BoardPackChoice): Promise<string | null> {
    const options: BoardPackOptions = { title: choice.title || snapshot.title, subtitle: choice.subtitle || undefined, company: choice.company || undefined, date: choice.date, confidential: choice.confidential }
    if (choice.format === 'docx') {
      const doc = { ...notebookDocument(snapshot, { subtitle: options.subtitle, company: options.company }), title: options.title, date: options.date, company: options.company }
      return this.save('docx', doc, { boardPack: true, confidential: options.confidential })
    }
    const [{ writePdf }, { rasterizeText, loadImageBytes }] = await Promise.all([import('../print/pdf'), import('../print/raster')])
    const pack = boardPackPages(snapshot, options)
    const bytes = await writePdf(pack.pages, { title: options.title, author: options.company, rasterize: rasterizeText, loadImage: loadImageBytes })
    const saved = await saveFileAs(fileName(options.title), bytes, 'pdf')
    return saved?.name ?? null
  }

  // ------------------------------------------------------------ dialogs

  private mount(element: ReturnType<typeof createElement>): void {
    this.close()
    const host = document.createElement('div')
    host.className = 'pres-dialog-host'
    document.body.appendChild(host)
    this.host = host
    this.root = createRoot(host)
    this.root.render(element)
  }

  close = (): void => {
    const root = this.root
    this.root = null
    this.host?.remove()
    this.host = null
    if (root) queueMicrotask(() => root.unmount())
  }

  /** Export › PowerPoint / Word: choose the selection, a chart or a notebook. */
  openExport(kind: 'pptx' | 'docx', initial?: ExportChoice): void {
    const unitId = this.api.getActiveWorkbook()?.getId()
    let selectionLabel: string | null = null
    try {
      const s = this.selection()
      selectionLabel = `${s.sheetName}!${s.label}`
    } catch {
      selectionLabel = null
    }
    const charts = unitId ? getChartController()?.charts(unitId) ?? [] : []
    const choices: Array<{ choice: ExportChoice; label: string }> = []
    if (selectionLabel) choices.push({ choice: { type: 'selection' }, label: `Selected cells (${selectionLabel}) as a table` })
    charts.forEach((chart, i) => choices.push({ choice: { type: 'chart', id: chart.id }, label: `Chart: ${chart.spec.title || `Chart ${i + 1}`}` }))
    for (const notebook of getNotebookSource()?.list() ?? []) choices.push({ choice: { type: 'notebook', id: notebook.id }, label: `Notebook: ${notebook.title}` })
    this.mount(createElement(ExportDialog, {
      kind,
      choices,
      initial,
      onClose: this.close,
      onExport: (choice: ExportChoice) => this.exportChoice(kind, choice),
    }))
  }

  /** Notebook › Export › Board pack…: cover details, then PDF or Word. */
  openBoardPack(snapshot: () => Promise<NotebookSnapshot | null>, format: 'pdf' | 'docx', defaults: { title: string; company: string }): void {
    this.mount(createElement(BoardPackDialog, {
      format,
      defaults,
      onClose: this.close,
      onExport: async (choice: BoardPackChoice) => {
        const snap = await snapshot()
        if (!snap) throw new Error('No notebook is open.')
        return this.boardPack(snap, choice)
      },
    }))
  }

  dispose(): void {
    this.close()
  }
}

let current: PresentRuntime | null = null

export function startPresent(engine: Engine): PresentRuntime {
  current ??= new PresentRuntime(engine)
  return current
}

export function disposePresent(): void {
  current?.dispose()
  current = null
}
