/**
 * Entry of the lazily loaded print implementation: building a print job
 * (sheets, pages, laid-out pages), the preview dialog, printing through the
 * browser and writing PDF files. Nothing here is in the initial bundle;
 * `index.ts` imports this module the first time Print or Export PDF is used.
 */
import type { FUniver, Injector, Univer, Workbook } from '@univerjs/presets'
import { createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { saveFileAs } from '../app/files'
import type { PageBreakLayer } from './breaks'
import type { PageSetupTab, PrintScope } from './current'
import { printDocumentHtml, renderPageHtml } from './html'
import { layoutPage, metricsCache, type PageLayout, type SheetSource } from './layout'
import type { CellRange, PrintSettings } from './model'
import { type Pagination, paginate } from './paginate'
import { writePdf, type RasterRequest } from './pdf'
import { sheetSource } from './source'
import type { PrintStore } from './store'
import { PrintDialog } from './ui/PrintDialog'

export interface JobSheet {
  unitId: string
  sheetId: string
  name: string
  settings: PrintSettings
  source: SheetSource
  pagination: Pagination
}

export interface PrintJob {
  title: string
  sheets: JobSheet[]
  pageCount: number
}

export class PrintController {
  private readonly injector: Injector
  private dialogHost: HTMLElement | null = null
  private dialogRoot: Root | null = null

  constructor(private readonly engine: { univer: Univer; univerAPI: FUniver }, readonly store: PrintStore, readonly layer: PageBreakLayer) {
    this.injector = engine.univer.__getInjector()
  }

  get api(): FUniver {
    return this.engine.univerAPI
  }

  private workbook(): Workbook | null {
    return this.api.getActiveWorkbook()?.getWorkbook() ?? null
  }

  /** The active sheet's selected ranges. */
  selection(): CellRange[] {
    const fSheet = this.api.getActiveWorkbook()?.getActiveSheet()
    const ranges = (fSheet?.getSelection()?.getActiveRangeList() ?? []).map((range) => range.getRange())
    return ranges.map((r) => ({ startRow: r.startRow, endRow: r.endRow, startColumn: r.startColumn, endColumn: r.endColumn }))
  }

  /**
   * Sheets and pages to print. Pages are numbered through the whole job (a
   * sheet's own first page number restarts the count), and &N is the job's
   * page count, as when Excel prints several sheets at once.
   */
  job(scope: PrintScope, options: { drawings?: boolean } = {}): PrintJob {
    const workbook = this.workbook()
    if (!workbook) return { title: 'Untitled', sheets: [], pageCount: 0 }
    const active = workbook.getActiveSheet()
    const worksheets = scope === 'workbook' ? workbook.getSheets().filter((sheet) => !sheet.isSheetHidden()) : [active]
    const selection = scope === 'selection' ? this.selection() : null
    const unitId = workbook.getUnitId()
    const sheets: JobSheet[] = []
    let next = 1
    for (const worksheet of worksheets) {
      const sheetId = worksheet.getSheetId()
      const settings = this.store.settings(unitId, sheetId)
      const source = sheetSource(this.injector, workbook, worksheet, { drawings: options.drawings })
      const first = settings.firstPageNumber ?? next
      const pagination = paginate(source, settings, { selection, firstPageNumber: first, ignorePrintArea: scope === 'selection' })
      next = first + pagination.pages.length
      sheets.push({ unitId, sheetId, name: worksheet.getName(), settings, source, pagination })
    }
    return { title: workbook.name || 'Untitled', sheets, pageCount: sheets.reduce((n, sheet) => n + sheet.pagination.pages.length, 0) }
  }

  /** Every page of a job, laid out. */
  layoutJob(job: PrintJob, only?: (sheet: JobSheet, pageIndex: number) => boolean): PageLayout[] {
    const date = new Date()
    const out: PageLayout[] = []
    for (const sheet of job.sheets) {
      const cache = metricsCache(sheet.source)
      sheet.pagination.pages.forEach((page, i) => {
        if (only && !only(sheet, i)) return
        out.push(layoutPage(sheet.source, sheet.settings, page, {
          hf: { page: page.number, pages: job.pageCount, date, file: job.title, sheet: sheet.name },
          pageOfSheet: i,
        }, cache))
      })
    }
    return out
  }

  layouts(scope: PrintScope): PageLayout[] {
    return this.layoutJob(this.job(scope))
  }

  /** One page as HTML (tests). */
  renderPageHtml(scope: PrintScope, index: number): string | null {
    const layout = this.layouts(scope)[index]
    return layout ? renderPageHtml(layout) : null
  }

  private markShown(job: PrintJob): void {
    for (const sheet of job.sheets) this.layer.markShown(sheet.unitId, sheet.sheetId)
  }

  /** Sends the pages to the browser's print dialog through a hidden frame (no new window). */
  async print(scope: PrintScope): Promise<number> {
    const job = this.job(scope)
    const layouts = this.layoutJob(job)
    this.markShown(job)
    if (!layouts.length) return 0
    await printThroughFrame(printDocumentHtml(layouts, job.title))
    return layouts.length
  }

  async pdfBytes(scope: PrintScope): Promise<Uint8Array> {
    const job = this.job(scope)
    const layouts = this.layoutJob(job)
    this.markShown(job)
    return writePdf(layouts, { title: job.title, rasterize: rasterizeText, loadImage: loadImageBytes })
  }

  /** Writes a PDF and offers to save it. Returns the saved file name, or null when cancelled or empty. */
  async exportPdf(scope: PrintScope): Promise<string | null> {
    const bytes = await this.pdfBytes(scope)
    const name = this.workbook()?.name || 'Untitled'
    const saved = await saveFileAs(name.replace(/\.(sheet|xlsx|xlsm|xls|csv)$/i, ''), bytes, 'pdf')
    return saved?.name ?? null
  }

  openDialog(mode: 'print' | 'pdf' = 'print', tab?: PageSetupTab): void {
    const fWorkbook = this.api.getActiveWorkbook()
    if (!fWorkbook) return
    this.closeDialog()
    const host = document.createElement('div')
    host.className = 'pr-dialog-host'
    document.body.appendChild(host)
    this.dialogHost = host
    this.dialogRoot = createRoot(host)
    this.dialogRoot.render(createElement(PrintDialog, { controller: this, mode, initialTab: tab ?? 'page', onClose: () => this.closeDialog() }))
    // As in Excel, the sheet shows its page breaks once it has been previewed.
    const sheetId = fWorkbook.getActiveSheet()?.getSheetId()
    if (sheetId) this.layer.markShown(fWorkbook.getId(), sheetId)
  }

  closeDialog(): void {
    const root = this.dialogRoot
    const host = this.dialogHost
    this.dialogRoot = null
    this.dialogHost = null
    if (root) queueMicrotask(() => root.unmount())
    host?.remove()
  }

  dispose(): void {
    this.closeDialog()
  }
}

export function startPrint(engine: { univer: Univer; univerAPI: FUniver }, store: PrintStore, layer: PageBreakLayer): PrintController {
  return new PrintController(engine, store, layer)
}

// ------------------------------------------------------------------ browser printing

function printThroughFrame(html: string): Promise<void> {
  return new Promise((resolve) => {
    const frame = document.createElement('iframe')
    frame.setAttribute('aria-hidden', 'true')
    frame.style.cssText = 'position:fixed;right:0;bottom:0;width:0;height:0;border:0;visibility:hidden'
    document.body.appendChild(frame)
    const doc = frame.contentDocument
    const win = frame.contentWindow
    if (!doc || !win) {
      frame.remove()
      resolve()
      return
    }
    doc.open()
    doc.write(html)
    doc.close()
    const images = [...doc.images]
    const ready = Promise.all(images.map((img) => (img.complete ? Promise.resolve() : new Promise<void>((done) => {
      img.onload = () => done()
      img.onerror = () => done()
    }))))
    let cleaned = false
    const cleanup = () => {
      if (cleaned) return
      cleaned = true
      setTimeout(() => frame.remove(), 1000)
      resolve()
    }
    void ready.then(() => {
      win.addEventListener('afterprint', cleanup)
      win.focus()
      win.print()
      // Some browsers block in print() and fire no afterprint; clean up either way.
      setTimeout(cleanup, 60_000)
    })
  })
}

// ------------------------------------------------------------------ PDF helpers (browser)

function canvasPng(canvas: HTMLCanvasElement): Promise<Uint8Array | null> {
  return new Promise((resolve) => {
    canvas.toBlob((blob) => {
      if (!blob) resolve(null)
      else void blob.arrayBuffer().then((buffer) => resolve(new Uint8Array(buffer)))
    }, 'image/png')
  })
}

/** Text the PDF's standard fonts cannot encode, drawn as a picture at 3x. */
async function rasterizeText(request: RasterRequest): Promise<Uint8Array | null> {
  const { clip, box, font, resolution } = request
  const canvas = document.createElement('canvas')
  canvas.width = Math.max(1, Math.ceil(clip.width * resolution))
  canvas.height = Math.max(1, Math.ceil(clip.height * resolution))
  const ctx = canvas.getContext('2d')
  if (!ctx) return null
  ctx.scale(resolution, resolution)
  ctx.translate(-clip.x, -clip.y)
  // Canvas units here are points; a font size in pt must be drawn in the same units.
  ctx.font = `${font.italic ? 'italic ' : ''}${font.bold ? 'bold ' : ''}${font.size}px "${font.family}", sans-serif`
  ctx.fillStyle = request.color
  ctx.textBaseline = 'alphabetic'
  const inner = box.width - request.padding * 2 - request.indent
  const words = request.text.split(/\r?\n/)
  const lines: string[] = []
  for (const paragraph of words) {
    if (!request.wrap) {
      lines.push(paragraph)
      continue
    }
    let line = ''
    for (const ch of paragraph) {
      if (line && ctx.measureText(line + ch).width > inner) {
        lines.push(line)
        line = ch
      } else line += ch
    }
    lines.push(line)
  }
  const lineHeight = font.size * 1.2
  const total = lines.length * lineHeight
  const top = request.vAlign === 'top' ? box.y + 1 : request.vAlign === 'middle' ? box.y + (box.height - total) / 2 : box.y + box.height - total - 1
  lines.forEach((line, i) => {
    const width = ctx.measureText(line).width
    const x = request.hAlign === 'left' ? box.x + request.padding + request.indent : request.hAlign === 'right' ? box.x + box.width - request.padding - request.indent - width : box.x + (box.width - width) / 2
    ctx.fillText(line, x, top + i * lineHeight + (lineHeight - font.size) / 2 + font.size * 0.8)
  })
  return canvasPng(canvas)
}

/** Any image URL (SVG icons, GIF, WebP, remote pictures) as PNG bytes. */
async function loadImageBytes(src: string): Promise<{ bytes: Uint8Array; type: 'png' } | null> {
  const image = new Image()
  image.crossOrigin = 'anonymous'
  const loaded = new Promise<boolean>((resolve) => {
    image.onload = () => resolve(true)
    image.onerror = () => resolve(false)
  })
  image.src = src
  if (!(await loaded)) return null
  const width = image.naturalWidth || 64
  const height = image.naturalHeight || 64
  // Vector icons are small; draw them large enough to stay sharp.
  const factor = /^data:image\/svg/.test(src) ? Math.max(1, Math.ceil(96 / Math.max(width, height))) : 1
  const canvas = document.createElement('canvas')
  canvas.width = width * factor
  canvas.height = height * factor
  const ctx = canvas.getContext('2d')
  if (!ctx) return null
  ctx.drawImage(image, 0, 0, canvas.width, canvas.height)
  try {
    const bytes = await canvasPng(canvas)
    return bytes ? { bytes, type: 'png' } : null
  } catch {
    // A picture from another site without CORS taints the canvas.
    return null
  }
}
