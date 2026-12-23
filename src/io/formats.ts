/**
 * Markdown and HTML tables on the clipboard: Copy as Markdown / Copy as HTML table
 * (cell context menu, Home tab, command palette), and pasting a Markdown table as
 * cells. HTML tables pasted from other apps are already split into cells by
 * Univer's own clipboard (it reads the `text/html` flavour), so only Markdown,
 * which arrives as plain text, is handled here.
 *
 * @returns a function that removes everything this installed.
 */
import { IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { parseNumber } from '../tools/shared/cells'

const COPY_MARKDOWN = 'file-formats.copy-markdown'
const COPY_HTML = 'file-formats.copy-html'

type Loaded = [typeof import('./tables'), typeof import('./tables-live')]
let loading: Promise<Loaded> | null = null
const loadTables = () => (loading ??= Promise.all([import('./tables'), import('./tables-live')]))

/** The selection as table rows, clipped to the used part of the sheet. */
async function selectionTable(univerAPI: FUniver) {
  const [, live] = await loadTables()
  const workbook = univerAPI.getActiveWorkbook()
  const fSheet = workbook?.getActiveSheet()
  const range = workbook?.getActiveRange()?.getRange()
  if (!fSheet || !range) throw new Error('Select the cells to copy first.')
  const sheet = fSheet.getSheet()
  const rect = live.clipToUsed(sheet, range)
  if (!rect) throw new Error('The selection is empty.')
  return live.readTable(sheet, rect)
}

async function writeClipboard(plain: string, html?: string): Promise<void> {
  if (html && typeof ClipboardItem !== 'undefined' && navigator.clipboard?.write) {
    await navigator.clipboard.write([new ClipboardItem({
      'text/html': new Blob([html], { type: 'text/html' }),
      'text/plain': new Blob([plain], { type: 'text/plain' }),
    })])
    return
  }
  await navigator.clipboard.writeText(plain)
}

/** The selection as GitHub-flavoured Markdown text. */
export async function selectionAsMarkdown(univerAPI: FUniver): Promise<string> {
  const [tables] = await loadTables()
  return tables.tableToMarkdown(await selectionTable(univerAPI))
}

/** The selection as an HTML `<table>` with inline styles. */
export async function selectionAsHtml(univerAPI: FUniver): Promise<string> {
  const [tables] = await loadTables()
  return tables.tableToHtml(await selectionTable(univerAPI))
}

/** A pasted Markdown cell's value: numbers as numbers, everything else as typed. */
function pastedValue(text: string): string | number | boolean | null {
  if (text === '') return null
  if (/^(true|false)$/i.test(text)) return text.toUpperCase() === 'TRUE'
  // Leading zeros ("007") and long digit strings (IDs) stay text.
  if (/^0\d/.test(text) || /^\d{16,}$/.test(text)) return text
  const number = parseNumber(text)
  return number !== null && !/%$/.test(text.trim()) ? number : text
}

export function installFileFormats(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  const notify = (content: string, type: 'success' | 'error' | 'warning' = 'success') => univerAPI.showMessage({ content, type: type as never, duration: type === 'error' ? 6000 : 3000 })

  const commands = injector.get(ICommandService)
  const copy = (kind: 'markdown' | 'html') => async () => {
    try {
      if (kind === 'markdown') {
        const markdown = await selectionAsMarkdown(univerAPI)
        await writeClipboard(markdown)
        notify('Copied as a Markdown table')
      } else {
        const html = await selectionAsHtml(univerAPI)
        await writeClipboard(html, html)
        notify('Copied as an HTML table')
      }
    } catch (error) {
      notify(`Could not copy: ${error instanceof Error ? error.message : String(error)}`, 'error')
    }
  }
  disposables.push(commands.registerCommand({ id: COPY_MARKDOWN, type: CommandType.COMMAND, handler: () => (void copy('markdown')(), true) }))
  disposables.push(commands.registerCommand({ id: COPY_HTML, type: CommandType.COMMAND, handler: () => (void copy('html')(), true) }))

  const entries = (prefix: string) => ({
    [COPY_MARKDOWN]: { order: 0, menuItemFactory: () => ({ id: COPY_MARKDOWN, type: MenuItemType.BUTTON, title: 'Copy as Markdown', tooltip: 'Copy the selection as a GitHub-flavoured Markdown table' }) },
    [COPY_HTML]: { order: 1, menuItemFactory: () => ({ id: COPY_HTML, type: MenuItemType.BUTTON, title: 'Copy as HTML table', tooltip: 'Copy the selection as an HTML table with its formatting' }) },
    order: 0,
    menuItemFactory: () => ({ id: prefix, type: MenuItemType.SUBITEMS, icon: 'file-formats-copy-as-icon', title: 'Copy as', tooltip: 'Copy the selection as a Markdown or HTML table' }),
  })
  const menus = injector.get(IMenuManagerService)
  menus.mergeMenu({ 'contextMenu.mainArea': { 'contextMenu.others': { 'file-formats.context.copy-as': { ...entries('file-formats.context.copy-as'), order: 30 } } } })
  // Home › Clipboard › Copy ▾, as in Excel: plain Copy first, then the Copy as… choices.
  menus.mergeMenu({ 'ribbon.start': { 'ribbon.start.history': { 'file-formats.ribbon.copy-as': {
    ...entries('file-formats.ribbon.copy-as'),
    order: 1.5,
    menuItemFactory: () => ({ id: 'file-formats.ribbon.copy-as', type: MenuItemType.SUBITEMS, title: 'Copy', tooltip: 'Copy the selection, or copy it as a picture or as a Markdown, HTML or PowerPoint/Word table' }),
    'file-formats.ribbon.copy': { order: -1, // A dropdown entry runs the command named by its id.
    menuItemFactory: () => ({ id: 'univer.command.copy', type: MenuItemType.BUTTON, title: 'Copy', tooltip: 'Copy the selection (Ctrl/Cmd+C)' }) },
  } } } })

  // ---- paste: a Markdown table on the clipboard becomes cells
  // The parser is loaded a few seconds after start-up, so it is there for the first paste.
  let loadedTables: typeof import('./tables') | null = null
  const warm = setTimeout(() => void loadTables().then(([module]) => { loadedTables = module }), 3000)
  disposables.push({ dispose: () => clearTimeout(warm) })
  disposables.push(univerAPI.addEvent(univerAPI.Event.BeforeClipboardPaste, (params) => {
    const text = params.text
    if (!text || !text.includes('|') || !text.includes('-')) return
    // Rich clipboard content with a table of its own is Univer's to paste.
    if (params.html && /<table[\s>]/i.test(params.html)) return
    const tables = loadedTables
    if (!tables) {
      void loadTables().then(([module]) => { loadedTables = module })
      return
    }
    const rows = tables.parseMarkdownTable(text)
    if (!rows || rows.length < 1 || rows[0].length < 1) return
    const range = params.workbook.getActiveRange()?.getRange()
    if (!range) return
    params.cancel = true
    const values = rows.map((row) => row.map(pastedValue))
    const target = params.worksheet.getRange(range.startRow, range.startColumn, values.length, values[0].length)
    void Promise.resolve(target.setValues(values as never)).then(() => {
      target.activate()
      notify(`Pasted a Markdown table: ${values.length} rows × ${values[0].length} columns`)
    })
  }))
  return () => disposables.forEach((d) => d.dispose())
}
