/**
 * Cell history's panels and actions (a lazy chunk; index.ts installs the
 * buttons, the overlay and the "changed recently" hints eagerly).
 *
 * - Cell History: every change to the active cell, newest first. Shared
 *   workbooks ask the collaboration server's journal (who, when, before → after,
 *   followed through row/column changes); other workbooks read the versions
 *   Version History saved. "Restore this value" is one undoable write.
 * - Show changes since…: the aligned compare between the workbook at that time
 *   and now, drawn on the overlay by kind, with a summary (and, shared, who).
 */
import type { FUniver } from '@univerjs/presets'
import type { ICommandService } from '@univerjs/presets'
import { createRoot, type Root } from 'react-dom/client'
import { appActions } from '../app/documents'
import { getCollab } from '../collab/current'
import { columnName } from '../io/a1'
import type { Snapshot } from '../workbook/diff'
import { idbAll, idbAvailable, STORES } from '../workbook/idb'
import { docKeyOf, type VersionRecord } from '../workbook/versions/feature'
import { changesBetween, type ChangesResult, highlightsOf } from './changes'
import type { Author, CellRecord, HistoryRecord, StructuralRecord } from './journal'
import { summaryText } from './journal'
import { localCellHistory, type LocalVersion } from './local'
import { previousOpen } from './opened'
import type { HistoryLayer } from './overlay'
import { ChangesPanel } from './ui/ChangesPanel'
import { CellHistoryPanel } from './ui/CellHistoryPanel'

export type Summary = CellRecord['before']

export interface HistoryEntry {
  id: string
  time: number
  author: Author | null
  kind: string
  /** Address the cell had then, when it differs from now. */
  then?: string
  before: string
  after: string
  /** The value "Restore this value" writes. */
  restore: Summary
  /** Optional second value to restore (the value before a shared change). */
  restoreBefore?: Summary
  note?: string
}

export interface CellTarget {
  unitId: string
  sheetId: string
  sheetName: string
  row: number
  col: number
  address: string
}

export interface CellHistoryState {
  target: CellTarget | null
  loading: boolean
  error: string | null
  shared: boolean
  entries: HistoryEntry[]
  /** Explains where the list stops or what it is based on. */
  footer: string | null
  selected: string | null
}

export type SincePreset = 'hour' | 'opened' | 'yesterday' | 'version' | 'time'

export interface ChangesState {
  active: boolean
  loading: boolean
  error: string | null
  label: string
  note: string | null
  result: ChangesResult | null
  authors: Record<string, Author | null>
  shared: boolean
}

export interface VersionChoice {
  id: string
  savedAt: number
  kind: string
}

/** The value of a summary as Univer cell data for set-range-values. */
export function cellDataFor(summary: Summary): Record<string, unknown> {
  if (!summary) return { v: null, f: null, si: null, p: null }
  if (summary.f !== undefined) return { f: summary.f, si: null, p: null }
  return { v: summary.v as string | number | boolean, f: null, si: null, p: null }
}

/** Writes `summary` into one cell as a single command (so one undo step). */
export async function restoreCell(commands: ICommandService, target: { unitId: string; sheetId: string; row: number; col: number }, summary: Summary): Promise<boolean> {
  return commands.executeCommand('sheet.command.set-range-values', {
    unitId: target.unitId,
    subUnitId: target.sheetId,
    range: { startRow: target.row, endRow: target.row, startColumn: target.col, endColumn: target.col },
    value: cellDataFor(summary),
  })
}

const address = (row: number, col: number) => `${columnName(col)}${row + 1}`
const fromContent = (content: { value: unknown; formula: string | null } | null): Summary => (!content ? null : content.formula ? { f: content.formula } : content.value === null ? null : { v: content.value })

export class HistoryController {
  panel: 'cell' | 'changes' | null = null
  cell: CellHistoryState = { target: null, loading: false, error: null, shared: false, entries: [], footer: null, selected: null }
  changes: ChangesState = { active: false, loading: false, error: null, label: '', note: null, result: null, authors: {}, shared: false }
  private version = 0
  private readonly listeners = new Set<() => void>()
  private root: Root | null = null
  private element: HTMLElement | null = null
  private readonly offs: Array<() => void> = []
  private cellRequest = 0
  private changesRequest = 0
  private followTimer: ReturnType<typeof setTimeout> | undefined

  constructor(private readonly api: FUniver, private readonly layer: HistoryLayer, private readonly commands: ICommandService) {
    const follow = this.api.addEvent(this.api.Event.SelectionChanged, () => {
      if (this.panel !== 'cell') return
      clearTimeout(this.followTimer)
      this.followTimer = setTimeout(() => void this.loadCell(), 150)
    })
    this.offs.push(() => follow.dispose())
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

  private mount(): void {
    if (this.root) return
    this.element = document.createElement('div')
    document.body.appendChild(this.element)
    this.root = createRoot(this.element)
    this.root.render(<><CellHistoryPanel controller={this} /><ChangesPanel controller={this} /></>)
  }

  /** The shared document open now on the collaboration server, if any. */
  shared(): { id: string; role: string; rev: number; waiting: number } | null {
    const collab = getCollab()
    const doc = collab?.state.doc
    const unitId = this.api.getActiveWorkbook()?.getId()
    // Internet rooms have no server-side journal (the relay stores ciphertext only): history is this browser's own.
    if (!doc || doc.internet || unitId !== `shared-${doc.id}`) return null
    return { id: doc.id, role: doc.role, rev: collab?.state.status?.rev ?? 0, waiting: collab?.state.status?.waiting ?? 0 }
  }

  canEdit(): boolean {
    const shared = this.shared()
    return !shared || shared.role !== 'view'
  }

  // ------------------------------------------------------------ cell history

  async openCell(): Promise<void> {
    this.mount()
    this.panel = 'cell'
    this.changed()
    await this.loadCell()
  }

  close(): void {
    this.panel = null
    this.changed()
  }

  private activeTarget(): CellTarget | null {
    const workbook = this.api.getActiveWorkbook()
    const sheet = workbook?.getActiveSheet()
    const cell = sheet?.getSelection()?.getCurrentCell()
    if (!workbook || !sheet || !cell) return null
    return { unitId: workbook.getId(), sheetId: sheet.getSheetId(), sheetName: sheet.getSheetName(), row: cell.actualRow, col: cell.actualColumn, address: address(cell.actualRow, cell.actualColumn) }
  }

  async loadCell(target = this.activeTarget()): Promise<void> {
    const id = ++this.cellRequest
    const shared = this.shared()
    this.cell = { target, loading: !!target, error: null, shared: !!shared, entries: [], footer: null, selected: null }
    this.changed()
    if (!target) return
    try {
      const result = shared ? await this.sharedHistory(shared, target) : await this.localHistory(target)
      if (id !== this.cellRequest) return
      this.cell = { ...this.cell, loading: false, entries: result.entries, footer: result.footer, selected: result.entries[0]?.id ?? null }
    } catch (error) {
      if (id !== this.cellRequest) return
      this.cell = { ...this.cell, loading: false, error: error instanceof Error ? error.message : String(error) }
    }
    this.changed()
  }

  private async sharedHistory(shared: NonNullable<ReturnType<HistoryController['shared']>>, target: CellTarget): Promise<{ entries: HistoryEntry[]; footer: string | null }> {
    const params = new URLSearchParams({ sheet: target.sheetId, row: String(target.row), col: String(target.col) })
    if (!shared.waiting) params.set('rev', String(shared.rev))
    const res = await fetch(`./api/collab/docs/${shared.id}/history?${params}`, { credentials: 'same-origin' })
    const data = await res.json().catch(() => ({})) as {
      error?: string
      changes?: Array<CellRecord & { author: Author | null }>
      born?: (StructuralRecord & { author: Author | null }) | null
      truncated?: boolean
      journalStart?: number | null
    }
    if (!res.ok) throw new Error(data.error ?? `The server answered ${res.status}.`)
    const entries: HistoryEntry[] = (data.changes ?? []).map((change) => ({
      id: `r${change.rev}-${change.row}-${change.col}`,
      time: change.time,
      author: change.author,
      kind: change.kind,
      then: change.row !== target.row || change.col !== target.col ? address(change.row, change.col) : undefined,
      before: summaryText(change.before),
      after: summaryText(change.after),
      restore: change.after,
      restoreBefore: change.before,
    }))
    let footer: string | null = null
    if (data.born) {
      const what = data.born.op === 'insert-sheet' ? 'sheet was added' : `${data.born.axis === 'col' ? 'column' : 'row'} was inserted`
      footer = `History starts ${new Date(data.born.time).toLocaleString()}, when this ${what}${data.born.author ? ` by ${data.born.author.name}` : ''}.`
    } else if (data.truncated) footer = 'Older changes are not shown.'
    else if (data.journalStart) footer = `History is kept from ${new Date(data.journalStart).toLocaleDateString()} (older changes are thinned).`
    if (shared.waiting) footer = `${footer ? `${footer} ` : ''}You have changes not yet on the server; they are not listed.`
    return { entries, footer }
  }

  private async versions(): Promise<LocalVersion[]> {
    if (!idbAvailable()) return []
    const name = appActions()?.info().name ?? this.api.getActiveWorkbook()?.getWorkbook().name ?? 'Untitled'
    const records = await idbAll<VersionRecord>(STORES.versions, { name: 'docKey', value: docKeyOf(name) }).catch(() => [] as VersionRecord[])
    return records.sort((a, b) => b.savedAt - a.savedAt).map((record) => ({ id: record.id, savedAt: record.savedAt, kind: record.kind, name: record.name, snapshot: JSON.parse(record.data) as Snapshot }))
  }

  async versionChoices(): Promise<VersionChoice[]> {
    if (!idbAvailable()) return []
    const name = appActions()?.info().name ?? this.api.getActiveWorkbook()?.getWorkbook().name ?? 'Untitled'
    const records = await idbAll<VersionRecord>(STORES.versions, { name: 'docKey', value: docKeyOf(name) }).catch(() => [] as VersionRecord[])
    return records.sort((a, b) => b.savedAt - a.savedAt).map(({ id, savedAt, kind }) => ({ id, savedAt, kind }))
  }

  private async localHistory(target: CellTarget): Promise<{ entries: HistoryEntry[]; footer: string | null }> {
    const workbook = this.api.getActiveWorkbook()
    if (!workbook) return { entries: [], footer: null }
    const versions = await this.versions()
    if (!versions.length) return { entries: [], footer: 'No saved versions of this workbook yet. Autosave (Version History) keeps them; the cell history is read from them.' }
    const history = localCellHistory(workbook.save() as unknown as Snapshot, versions, target.sheetId, target.row, target.col)
    const kindLabel: Record<string, string> = { auto: 'Autosaved', save: 'Saved', 'before-restore': 'Before a restore', signoff: 'Signed off' }
    const entries: HistoryEntry[] = history.entries.map((entry) => ({
      id: entry.versionId,
      time: entry.time,
      author: null,
      kind: kindLabel[entry.versionKind] ?? entry.versionKind,
      then: entry.row !== target.row || entry.col !== target.col ? address(entry.row, entry.col) : undefined,
      before: entry.text,
      after: entry.newerText,
      restore: fromContent(entry.content),
    }))
    let footer = `From ${history.versions} saved version${history.versions === 1 ? '' : 's'} on this device.`
    if (history.stoppedAt) footer += ` Before ${new Date(history.stoppedAt.time).toLocaleString()} this ${history.stoppedAt.reason} did not exist.`
    return { entries, footer }
  }

  select(id: string): void {
    this.cell = { ...this.cell, selected: id }
    this.changed()
  }

  async restore(summary: Summary): Promise<boolean> {
    const target = this.cell.target
    if (!target || !this.canEdit()) return false
    if (summary?.f === '=(shared formula)') return false
    const ok = await restoreCell(this.commands, target, summary)
    if (ok) setTimeout(() => void this.loadCell(target), this.shared() ? 600 : 50)
    return ok
  }

  // ------------------------------------------------------------ changes since

  async openChanges(): Promise<void> {
    this.mount()
    this.panel = 'changes'
    this.changed()
  }

  /** The time a preset means, or null when it is not available. */
  presetTime(preset: SincePreset, now = Date.now()): number | null {
    if (preset === 'hour') return now - 3600_000
    if (preset === 'yesterday') {
      const start = new Date(now)
      start.setHours(0, 0, 0, 0)
      return start.getTime() - 86_400_000
    }
    if (preset === 'opened') return previousOpen(this.docKey())
    return null
  }

  docKey(): string {
    const shared = this.shared()
    if (shared) return `shared:${shared.id}`
    return docKeyOf(appActions()?.info().name ?? this.api.getActiveWorkbook()?.getWorkbook().name ?? 'Untitled')
  }

  async showChanges(choice: { time?: number; versionId?: string; label: string }): Promise<ChangesResult | null> {
    const workbook = this.api.getActiveWorkbook()
    if (!workbook) return null
    const id = ++this.changesRequest
    const shared = this.shared()
    this.changes = { ...this.changes, loading: true, error: null, label: choice.label, shared: !!shared }
    this.changed()
    try {
      let before: Snapshot | null = null
      let note: string | null = null
      let journal: { records: HistoryRecord[]; authors: Record<string, Author | null>; exact: boolean; complete: boolean } | undefined
      if (shared && choice.time !== undefined) {
        const res = await fetch(`./api/collab/docs/${shared.id}/changes?since=${Math.max(0, Math.floor(choice.time))}`, { credentials: 'same-origin' })
        const data = await res.json().catch(() => ({})) as {
          error?: string
          baseRev: number
          covered: boolean
          snapshot: { rev: number; exact: boolean; workbook: Snapshot } | null
          records: HistoryRecord[]
          authors: Record<string, Author | null>
        }
        if (!res.ok) throw new Error(data.error ?? `The server answered ${res.status}.`)
        before = data.snapshot?.workbook ?? {}
        journal = { records: data.records, authors: data.authors, exact: data.snapshot?.exact ?? true, complete: data.covered }
        if (data.covered) note = 'From the server’s change journal: every change since then, followed through inserted and deleted rows and columns.'
        else if (data.snapshot && !data.snapshot.exact) note = `Revision ${data.baseRev} was compacted away on the server: compared with the nearest snapshot (revision ${data.snapshot?.rev}); cells changed in between are taken from the change journal.`
        if (!data.covered) note = `${note ? `${note} ` : ''}The change journal does not reach back that far; older changes are not attributed.`
      } else {
        const versions = await this.versions()
        let version: LocalVersion | undefined
        if (choice.versionId) version = versions.find((v) => v.id === choice.versionId)
        else if (choice.time !== undefined) {
          version = versions.find((v) => v.savedAt <= choice.time!)
          if (!version && versions.length) {
            version = versions[versions.length - 1]
            note = `No version saved that early; compared with the oldest version (${new Date(version.savedAt).toLocaleString()}).`
          }
        }
        if (!version) throw new Error('No saved version to compare with. Version History saves them as you work (autosave) and on every Save.')
        before = version.snapshot
        if (!note) note = `Compared with the version saved ${new Date(version.savedAt).toLocaleString()}.`
      }
      const result = changesBetween(before, workbook.save() as unknown as Snapshot, journal)
      if (shared) result.other = []
      if (id !== this.changesRequest) return null
      this.changes = { active: true, loading: false, error: null, label: choice.label, note, result, authors: journal?.authors ?? {}, shared: !!shared }
      this.layer.setHighlights(highlightsOf(workbook.getId(), result))
      this.changed()
      return result
    } catch (error) {
      if (id !== this.changesRequest) return null
      this.changes = { ...this.changes, loading: false, error: error instanceof Error ? error.message : String(error) }
      this.changed()
      return null
    }
  }

  clearChanges(): void {
    this.changes = { ...this.changes, active: false, result: null, note: null, error: null }
    this.layer.setHighlights(null)
    this.changed()
  }

  /** Selects a cell (or row/column) and brings it into view. */
  jump(sheetId: string, row: number, col: number, size: { rows?: number; cols?: number } = {}): void {
    const workbook = this.api.getActiveWorkbook()
    const sheet = workbook?.getSheetBySheetId(sheetId)
    if (!workbook || !sheet) return
    workbook.setActiveSheet(sheet)
    sheet.getRange(row, col, size.rows ?? 1, size.cols ?? 1).activate()
  }

  dispose(): void {
    clearTimeout(this.followTimer)
    this.offs.forEach((off) => off())
    this.layer.setHighlights(null)
    const root = this.root
    this.root = null
    if (root) queueMicrotask(() => root.unmount())
    this.element?.remove()
  }
}

export function startHistory(api: FUniver, layer: HistoryLayer, commands: ICommandService): HistoryController {
  return new HistoryController(api, layer, commands)
}
