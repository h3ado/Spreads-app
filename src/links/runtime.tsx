/**
 * The Edit Links dialog and the file picking behind Update Values and Change
 * Source (lazy chunk). Reading the linked file goes through src/io, so any
 * format the app opens can be a link source.
 */
import type { FUniver } from '@univerjs/presets'
import { useState, useSyncExternalStore } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { decodeFile } from '../io'
import { readRemembered, rememberHandle } from './handles'
import { fileKey } from './refs'
import { useEscapeToClose } from '../app/use-escape'
import { cachedExtent, type LinkSummary, type LinksService, type SourceBook, type UpdateResult } from './service'
import type { LinksStore } from './store'
import './ui/links.css'

interface PickedFile {
  name: string
  bytes: Uint8Array
}

const OPEN_TYPES = [{ description: 'Spreadsheets', accept: { 'application/octet-stream': ['.xlsx', '.xlsm', '.xls', '.xlsb', '.ods', '.csv', '.sheet'] } }]

/** Asks for a file; remembers its handle under `key` where the browser can. */
async function pick(key: string | null): Promise<PickedFile | null> {
  const picker = (window as unknown as { showOpenFilePicker?: (options: unknown) => Promise<FileSystemFileHandle[]> }).showOpenFilePicker
  if (picker) {
    try {
      const [handle] = await picker({ types: OPEN_TYPES })
      const file = await handle.getFile()
      if (key) await rememberHandle(key, handle).catch(() => undefined)
      await rememberHandle(fileKey(file.name), handle).catch(() => undefined)
      return { name: file.name, bytes: new Uint8Array(await file.arrayBuffer()) }
    } catch (error) {
      if (error instanceof DOMException && error.name === 'AbortError') return null
      throw error
    }
  }
  const { openFile } = await import('../app/files')
  const opened = await openFile()
  return opened ? { name: opened.name, bytes: opened.bytes } : null
}

export class LinksController {
  private root: Root | null = null
  private element: HTMLElement | null = null
  private version = 0
  private readonly listeners = new Set<() => void>()
  open = false
  message: { text: string; tone: 'info' | 'error' } | null = null
  busy = false
  private readonly offStore: () => void

  constructor(private readonly api: FUniver, readonly service: LinksService, store: LinksStore) {
    this.offStore = store.subscribe(() => this.changed())
  }

  subscribe = (listener: () => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getVersion = () => this.version

  private changed(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  private say(text: string, tone: 'info' | 'error' = 'info'): void {
    this.message = { text, tone }
    this.changed()
  }

  show(): void {
    if (!this.root) {
      this.element = document.createElement('div')
      document.body.appendChild(this.element)
      this.root = createRoot(this.element)
      this.root.render(<Host controller={this} />)
    }
    this.open = true
    this.message = null
    this.changed()
  }

  close(): void {
    this.open = false
    this.changed()
  }

  private async read(file: PickedFile): Promise<SourceBook> {
    return (await decodeFile(file.name, file.bytes)) as SourceBook
  }

  private report(result: UpdateResult, from: string): string {
    const missing = result.missingSheets.length ? ` Not in ${from}: ${result.missingSheets.join(', ')} (those references show #REF!).` : ''
    return `Updated ${result.file} from ${from}: ${result.cells.toLocaleString()} value(s).${missing}`
  }

  /** Update Values: the given file, else the remembered one, else the picker. */
  async update(file: string, source?: PickedFile): Promise<UpdateResult | null> {
    this.busy = true
    this.changed()
    try {
      const chosen = source ?? (await readRemembered(fileKey(file))) ?? (await pick(fileKey(file)))
      if (!chosen) return null
      const result = this.service.update(file, await this.read(chosen))
      this.say(this.report(result, chosen.name))
      return result
    } catch (error) {
      this.say(`Could not update ${file}: ${error instanceof Error ? error.message : String(error)}`, 'error')
      return null
    } finally {
      this.busy = false
      this.changed()
    }
  }

  async changeSource(from: string, source?: PickedFile): Promise<UpdateResult | null> {
    this.busy = true
    this.changed()
    try {
      const chosen = source ?? (await pick(null))
      if (!chosen) return null
      const result = this.service.changeSource(from, chosen.name, await this.read(chosen))
      this.say(`Formulas now refer to ${chosen.name}. ${this.report(result, chosen.name)}`)
      return result
    } catch (error) {
      this.say(`Could not change the source: ${error instanceof Error ? error.message : String(error)}`, 'error')
      return null
    } finally {
      this.busy = false
      this.changed()
    }
  }

  breakLink(file: string): number {
    const count = this.service.breakLink(file)
    this.say(`${count} formula(s) referring to ${file} were replaced by their values. Undo (Ctrl/Cmd+Z) brings them back.`)
    return count
  }

  dispose(): void {
    this.offStore()
    const root = this.root
    this.root = null
    if (root) queueMicrotask(() => root.unmount())
    this.element?.remove()
  }
}

const STATUS: Record<LinkSummary['status'], string> = { cached: 'Values saved in the file', updated: 'Updated', missing: 'No values (update to read them)' }

function Dialog({ controller }: { controller: LinksController }) {
  const links = controller.service.list()
  const [selected, setSelected] = useState<string | null>(null)
  const current = links.find((link) => link.file === selected) ?? links[0] ?? null
  const [confirming, setConfirming] = useState(false)
  useEscapeToClose(() => (confirming ? setConfirming(false) : controller.close()))
  return (
    <div className="lk-overlay" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && controller.close()}>
      <div className="lk-dialog" role="dialog" aria-modal="true" aria-label="Edit Links">
        <div className="lk-head">
          <span>Edit Links</span>
          <button type="button" onClick={() => controller.close()} aria-label="Close">×</button>
        </div>
        <div className="lk-body">
          {links.length ? (
            <table className="lk-table">
              <thead><tr><th>Source</th><th>Status</th><th>Updated</th><th>Formulas</th><th>Cached values</th></tr></thead>
              <tbody>
                {links.map((link) => (
                  <tr key={link.id} className={current?.file === link.file ? 'lk-row--selected' : ''} onClick={() => { setSelected(link.file); setConfirming(false) }}>
                    <td title={link.target ?? link.file}>{link.file}</td>
                    <td className={`lk-status lk-status--${link.status}`}>{STATUS[link.status]}</td>
                    <td>{link.updatedAt ? new Date(link.updatedAt).toLocaleString() : ''}</td>
                    <td>{link.formulas}</td>
                    <td>{cachedExtent(link)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          ) : <div className="lk-muted">This workbook does not refer to other workbooks. Type a reference such as <code>=[Prices.xlsx]Sheet1!A1</code> to create one.</div>}
          {controller.message ? <div className={`lk-message lk-message--${controller.message.tone}`}>{controller.message.text}</div> : null}
          <div className="lk-muted lk-note">Browsers cannot open a file by its path: Update Values asks for the file the first time and remembers it where the browser allows.</div>
        </div>
        <div className="lk-foot">
          {confirming && current ? (
            <>
              <span>Replace the {current.formulas} formula(s) that refer to {current.file} with their values?</span>
              <button type="button" className="lk-danger" onClick={() => { controller.breakLink(current.file); setConfirming(false) }}>Break Link</button>
              <button type="button" onClick={() => setConfirming(false)}>Cancel</button>
            </>
          ) : (
            <>
              <button type="button" className="lk-primary" disabled={!current || controller.busy} onClick={() => current && void controller.update(current.file)}>Update Values</button>
              <button type="button" disabled={!current || controller.busy} onClick={() => current && void controller.changeSource(current.file)}>Change Source…</button>
              <button type="button" disabled={!current || controller.busy} onClick={() => setConfirming(true)}>Break Link</button>
              <button type="button" onClick={() => controller.close()}>Close</button>
            </>
          )}
        </div>
      </div>
    </div>
  )
}

function Host({ controller }: { controller: LinksController }) {
  useSyncExternalStore(controller.subscribe, controller.getVersion)
  return controller.open ? <Dialog controller={controller} /> : null
}

export function startLinks(api: FUniver, service: LinksService, store: LinksStore): LinksController {
  return new LinksController(api, service, store)
}
