/**
 * Presentation output (src/present): Copy as › Table for PowerPoint/Word and
 * Picture (cell menu and Home tab), Export › PowerPoint (.pptx)… / Word (.docx)…,
 * chart and notebook exports, board packs. This eager part registers the commands
 * and menus and writes the clipboard; everything else is the lazy `runtime.ts`.
 *
 * The clipboard item is created synchronously inside the click (Safari only allows
 * writes started in the user's gesture) with promises the lazy chunk fulfils. When
 * the browser cannot write several flavours (no `ClipboardItem`), the plain text
 * (tab-separated) is written instead and the message says so.
 *
 * @returns a function that removes everything this installed.
 */
import { IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { clipboardSupport } from './clipboard'
import type { Flavours } from './runtime'
import { type PresentActions, setPresentActions } from './sources'

export const COPY_TABLE_COMMAND = 'present.copy-table'
export const COPY_PICTURE_COMMAND = 'present.copy-picture'
export const EXPORT_PPTX_COMMAND = 'present.export-pptx'
export const EXPORT_DOCX_COMMAND = 'present.export-docx'

type Runtime = import('./runtime').PresentRuntime

const blob = (data: string | Uint8Array | null | undefined, type: string): Blob => {
  if (data === null || data === undefined) throw new Error('Nothing to copy.')
  return new Blob([typeof data === 'string' ? data : data.slice()], { type })
}

/**
 * Writes clipboard flavours. `want` says which; a picture the browser cannot take
 * (or that could not be drawn) is left out on a second try.
 */
export async function writeClipboard(flavours: Promise<Flavours>, want: Array<'html' | 'text' | 'png'>): Promise<'all' | 'no-picture' | 'text'> {
  const support = clipboardSupport()
  if (!support.rich) {
    const f = await flavours
    if (!f.text) throw new Error('This browser can only copy text.')
    await navigator.clipboard.writeText(f.text)
    return 'text'
  }
  const item = (types: Array<'html' | 'text' | 'png'>) => {
    const entries: Record<string, Promise<Blob>> = {}
    if (types.includes('html')) entries['text/html'] = flavours.then((f) => blob(f.html, 'text/html'))
    if (types.includes('text')) entries['text/plain'] = flavours.then((f) => blob(f.text, 'text/plain'))
    if (types.includes('png') && support.png) entries['image/png'] = flavours.then((f) => blob(f.png, 'image/png'))
    return new ClipboardItem(entries)
  }
  try {
    await navigator.clipboard.write([item(want)])
    return want.includes('png') && !support.png ? 'no-picture' : 'all'
  } catch (error) {
    const rest = want.filter((type) => type !== 'png')
    if (!want.includes('png') || !rest.length) throw error
    await navigator.clipboard.write([item(rest)])
    return 'no-picture'
  }
}

export function installPresent(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  let disposed = false
  let runtime: Runtime | null = null
  let loading: Promise<Runtime | null> | null = null
  const load = (): Promise<Runtime | null> => {
    loading ??= import('./runtime').then((module) => {
      if (!disposed) runtime = module.startPresent(engine)
      return runtime
    })
    return loading
  }
  const notify = (content: string, type: 'success' | 'error' | 'warning' = 'success') => univerAPI.showMessage({ content, type: type as never, duration: type === 'error' ? 6000 : 3000 })
  const failed = (error: unknown) => notify(`Could not copy: ${error instanceof Error ? error.message : String(error)}`, 'error')

  const copy = (kind: 'table' | 'picture') => {
    const flavours = load().then((r) => {
      if (!r) throw new Error('The spreadsheet has been closed.')
      return r.copyFlavours(kind)
    })
    // Keep an early failure (an empty selection) from surfacing as an unhandled rejection.
    flavours.catch(() => undefined)
    void writeClipboard(flavours, kind === 'table' ? ['html', 'text', 'png'] : ['png']).then((how) => {
      if (kind === 'picture') notify('Copied as a picture')
      else if (how === 'text') notify('Copied as tab-separated text (this browser cannot copy formatted tables)', 'warning')
      else notify(how === 'all' ? 'Copied as a table for PowerPoint or Word (with a picture)' : 'Copied as a table for PowerPoint or Word')
    }, failed)
  }
  const openExport: PresentActions['openExport'] = (kind, initial) => {
    void load().then((r) => r?.openExport(kind, initial))
  }
  setPresentActions({
    openExport,
    copyChartPicture: async (chartId) => {
      const flavours = load().then((r) => {
        if (!r) throw new Error('The spreadsheet has been closed.')
        return r.chartPicture(chartId)
      })
      flavours.catch(() => undefined)
      try {
        await writeClipboard(flavours, ['png'])
        notify('Copied the chart as a picture')
      } catch (error) {
        failed(error)
      }
    },
    exportNotebook: async (kind, snapshot) => {
      const r = await load()
      const snap = await snapshot()
      if (!r || !snap) return null
      return r.exportNotebook(kind, snap)
    },
    openBoardPack: (format, snapshot, defaults) => {
      void load().then((r) => r?.openBoardPack(snapshot, format, defaults))
    },
  })
  disposables.push({ dispose: () => setPresentActions(null) })

  const commands = injector.get(ICommandService)
  const command = (id: string, run: () => void) => disposables.push(commands.registerCommand({ id, type: CommandType.COMMAND, handler: () => (run(), true) }))
  command(COPY_TABLE_COMMAND, () => copy('table'))
  command(COPY_PICTURE_COMMAND, () => copy('picture'))
  command(EXPORT_PPTX_COMMAND, () => openExport('pptx'))
  command(EXPORT_DOCX_COMMAND, () => openExport('docx'))

  // Into the Copy as submenu of src/io/formats.ts (cell menu and Home tab).
  const entries = {
    [COPY_TABLE_COMMAND]: { order: 2, menuItemFactory: () => ({ id: COPY_TABLE_COMMAND, type: MenuItemType.BUTTON, title: 'Table for PowerPoint/Word', tooltip: 'Copy the selection as a formatted table (numbers as shown, fonts, fills, borders, merged cells) that PowerPoint and Word paste as a native table, with a picture and plain text as well' }) },
    [COPY_PICTURE_COMMAND]: { order: 3, menuItemFactory: () => ({ id: COPY_PICTURE_COMMAND, type: MenuItemType.BUTTON, title: 'Picture', tooltip: 'Copy the selection as a picture (as it prints, without gridlines)' }) },
  }
  const menus = injector.get(IMenuManagerService)
  menus.mergeMenu({ 'contextMenu.mainArea': { 'contextMenu.others': { 'file-formats.context.copy-as': entries } } })
  menus.mergeMenu({ 'ribbon.start': { 'ribbon.start.history': { 'file-formats.ribbon.copy-as': {
    ...entries,
    // Under the ribbon's Copy ▾ this entry is named in full, as in Excel.
    [COPY_PICTURE_COMMAND]: { order: 3, menuItemFactory: () => ({ ...entries[COPY_PICTURE_COMMAND].menuItemFactory(), title: 'Copy as Picture' }) },
  } } } })

  if (import.meta.env.DEV) {
    ;(window as unknown as { __present?: unknown }).__present = {
      ready: () => load(),
      flavours: async (kind: 'table' | 'picture') => {
        const f = await (await load())!.copyFlavours(kind)
        return { html: f.html ?? null, text: f.text ?? null, pngBytes: f.png?.length ?? 0 }
      },
    }
  }

  return () => {
    disposed = true
    runtime?.dispose()
    disposables.forEach((d) => d.dispose())
    if (import.meta.env.DEV) delete (window as unknown as { __present?: unknown }).__present
  }
}
