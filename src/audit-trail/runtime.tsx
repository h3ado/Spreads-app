/**
 * The audit trail's lazy part: the controller behind the Audit Trail panel, the Sign Off
 * dialog and the "Why did this change?" bar; signing, verifying, and the change report.
 * index.ts installs the store, the tracker and the buttons eagerly.
 */
import type { FUniver, Injector } from '@univerjs/presets'
import { createRoot, type Root } from 'react-dom/client'
import { appActions } from '../app/documents'
import { getCollab } from '../collab/current'
import { getPrintActions } from '../print/current'
import type { Snapshot } from '../workbook/diff'
import { docKeyOf } from '../workbook/versions/feature'
import { writeReport, type WrittenReport } from './apply-report'
import {
  type AuditSettings, type InputEdit, type LogRow, logRows, type MarkedArea, type Role, type SignOff, signOffList, signOffStatus, type SignOffStatus, type VerifyResult,
} from './model'
import { buildChangeReport, type ChangeReport, reportCells } from './report'
import { createSignOff, findSignedVersion, verifySignOff } from './signoff'
import { contentSha256 } from './snapshot'
import type { AuditTrailStore } from './store'
import type { InputTracker } from './tracker'
import { AuditUi } from './ui/AuditTrail'
import './ui/audit-trail.css'

const REVIEWER_KEY = 'spreadsheet.signoff.reviewer'

export interface SignOffRequest {
  label?: string
  reviewer: string
  role: Role
  note?: string
}

export interface ReportRequest {
  /** Sign-off id the period starts at. */
  from: string
  /** Sign-off id, or 'now'. */
  to: string | 'now'
  notebook?: boolean
  /** Open Export PDF on the new sheet afterwards. */
  pdf?: boolean
}

export interface Message {
  kind: 'info' | 'error'
  text: string
}

export class AuditTrailController {
  panel = false
  signOffOpen = false
  reason: { unitId: string; edit: InputEdit } | null = null
  message: Message | null = null
  busy = false
  contentSha: string | null = null
  readonly checks = new Map<string, VerifyResult>()
  private version = 0
  private readonly listeners = new Set<() => void>()
  private root: Root | null = null
  private element: HTMLElement | null = null
  private readonly offs: Array<() => void> = []
  private hashTimer: ReturnType<typeof setTimeout> | undefined
  private hashRun = 0

  constructor(readonly api: FUniver, private readonly injector: Injector, readonly store: AuditTrailStore, private readonly tracker: InputTracker) {
    this.offs.push(store.subscribe(() => {
      this.queueHash()
      this.changed()
    }))
    const mutations = api.addEvent(api.Event.CommandExecuted, (command) => {
      if (command.type === 2 && this.panel) this.queueHash()
    })
    this.offs.push(() => mutations.dispose())
    const created = api.addEvent(api.Event.WorkbookCreated, () => {
      this.checks.clear()
      this.reason = null
      this.queueHash()
      this.changed()
    })
    this.offs.push(() => created.dispose())
  }

  subscribe = (listener: () => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getVersion = () => this.version

  changed(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  private mount(): void {
    if (this.root) return
    this.element = document.createElement('div')
    document.body.appendChild(this.element)
    this.root = createRoot(this.element)
    this.root.render(<AuditUi controller={this} />)
  }

  unitId(): string {
    return this.api.getActiveWorkbook()?.getId() ?? ''
  }

  state() {
    return this.store.get(this.unitId())
  }

  docName(): string {
    return appActions()?.info().name ?? this.api.getActiveWorkbook()?.getWorkbook().name ?? 'Untitled'
  }

  docKey(): string {
    return docKeyOf(this.docName())
  }

  /** The reviewer's name to suggest: the collaboration display name, else the last one used here. */
  suggestedReviewer(): string {
    return getCollab()?.state.user?.name ?? globalThis.localStorage?.getItem(REVIEWER_KEY) ?? ''
  }

  openPanel(): void {
    this.mount()
    this.panel = true
    this.queueHash(0)
    this.changed()
  }

  closePanel(): void {
    this.panel = false
    this.changed()
  }

  openSignOff(): void {
    this.mount()
    this.signOffOpen = true
    this.message = null
    this.changed()
  }

  closeSignOff(): void {
    this.signOffOpen = false
    this.changed()
  }

  say(text: string, kind: Message['kind'] = 'info'): void {
    this.message = { kind, text }
    this.changed()
  }

  // ------------------------------------------------------------------ hashes and status

  private queueHash(delay = 400): void {
    clearTimeout(this.hashTimer)
    this.hashTimer = setTimeout(() => void this.refreshHash(), delay)
  }

  /** The current content hash (what "superseded" compares). */
  async refreshHash(): Promise<string | null> {
    const run = ++this.hashRun
    const workbook = this.api.getActiveWorkbook()
    if (!workbook) return null
    const sha = await contentSha256(workbook.save() as unknown as Record<string, unknown>, this.state().settings.reportSheets)
    if (run === this.hashRun && sha !== this.contentSha) {
      this.contentSha = sha
      this.changed()
    }
    return sha
  }

  statusOf(signoff: SignOff): SignOffStatus {
    return signOffStatus(signoff, this.contentSha, this.checks.get(signoff.id))
  }

  async statuses(): Promise<Array<{ id: string; label: string; role: Role; status: SignOffStatus; check?: VerifyResult['result'] }>> {
    await this.refreshHash()
    return signOffList(this.state()).map((s) => ({ id: s.id, label: s.label, role: s.role, status: this.statusOf(s), ...(this.checks.get(s.id) ? { check: this.checks.get(s.id)!.result } : {}) }))
  }

  // ------------------------------------------------------------------ actions

  async signOff(request: SignOffRequest): Promise<SignOff | null> {
    const workbook = this.api.getActiveWorkbook()
    if (!workbook || this.busy) return null
    const unitId = workbook.getId()
    this.busy = true
    this.changed()
    try {
      const state = this.store.get(unitId)
      const signoff = await createSignOff({
        snapshot: workbook.save() as unknown as Record<string, unknown>,
        docKey: this.docKey(),
        docName: this.docName(),
        label: request.label ?? '',
        reviewer: request.reviewer,
        role: request.role,
        note: request.note ?? '',
        excludeSheets: state.settings.reportSheets,
      }, state)
      this.store.set(unitId, `signoff:${signoff.id}`, signoff)
      // Counting formula and structure edits starts again from this sign-off.
      for (const key of Object.keys(this.store.get(unitId).counts)) this.store.set(unitId, `counts:${key}`, null)
      try {
        globalThis.localStorage?.setItem(REVIEWER_KEY, signoff.reviewer)
      } catch {
        // Private mode: nothing to remember.
      }
      this.checks.set(signoff.id, { at: Date.now(), result: 'ok' })
      this.contentSha = signoff.contentSha
      this.signOffOpen = false
      this.say(`Signed off "${signoff.label}" as ${signoff.role} (${signoff.reviewer}). Recorded on this computer; not a legal e-signature.`)
      return signoff
    } catch (error) {
      this.say(error instanceof Error ? error.message : String(error), 'error')
      return null
    } finally {
      this.busy = false
      this.changed()
    }
  }

  async verify(id: string): Promise<{ status: SignOffStatus; check: VerifyResult } | null> {
    const signoff = this.state().signoffs[id]
    if (!signoff) return null
    const check = await verifySignOff(signoff, this.docKey())
    this.checks.set(id, check)
    await this.refreshHash()
    const status = this.statusOf(signoff)
    const text = check.result === 'missing'
      ? `"${signoff.label}": the signed version is not in Version History on this computer, so only the workbook's current content could be compared (${status === 'superseded' ? 'changed since' : 'unchanged'}).`
      : check.result === 'mismatch'
        ? `"${signoff.label}": the saved version no longer matches the recorded SHA-256.`
        : status === 'superseded'
          ? `"${signoff.label}": the saved version matches its SHA-256; the workbook has changed since (superseded).`
          : `"${signoff.label}": verified — the saved version matches its SHA-256 and the workbook has not changed since.`
    this.say(text, check.result === 'mismatch' ? 'error' : 'info')
    return { status, check }
  }

  rows(): LogRow[] {
    return logRows(this.state())
  }

  attachReason(editId: string, text: string): boolean {
    const unitId = this.reason?.edit.id === editId ? this.reason.unitId : this.unitId()
    const edit = this.store.get(unitId).edits[editId]
    const reason = text.trim()
    if (!edit) return false
    const next: InputEdit = { ...edit }
    if (reason) next.reason = reason
    else delete next.reason
    this.store.set(unitId, `edit:${editId}`, next)
    if (this.reason?.edit.id === editId) this.reason = null
    this.changed()
    return true
  }

  askReason(unitId: string, edit: InputEdit): void {
    this.mount()
    this.reason = { unitId, edit }
    this.changed()
  }

  dismissReason(): void {
    this.reason = null
    this.changed()
  }

  setSettings(patch: Partial<AuditSettings>): void {
    const unitId = this.unitId()
    const settings = { ...this.store.get(unitId).settings, ...patch }
    this.store.set(unitId, 'settings', settings)
    if (patch.marked) this.tracker.invalidate(unitId)
  }

  /** Marks (or unmarks) the selected cells as inputs. */
  markSelection(mark: boolean): number {
    const workbook = this.api.getActiveWorkbook()
    const sheet = workbook?.getActiveSheet()
    const ranges = sheet?.getSelection()?.getActiveRangeList() ?? []
    if (!workbook || !sheet || !ranges.length) return 0
    const sheetId = sheet.getSheetId()
    const areas: MarkedArea[] = ranges.map((r: { getRange(): { startRow: number; endRow: number; startColumn: number; endColumn: number } }) => {
      const range = r.getRange()
      return { sheetId, startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn }
    })
    const current = this.state().settings.marked
    const overlaps = (a: MarkedArea, b: MarkedArea) => a.sheetId === b.sheetId && a.startRow <= b.endRow && b.startRow <= a.endRow && a.startColumn <= b.endColumn && b.startColumn <= a.endColumn
    const marked = mark ? [...current, ...areas] : current.filter((m) => !areas.some((a) => overlaps(a, m)))
    this.setSettings({ marked })
    this.say(mark ? 'The selected cells are marked as inputs: changes to them are logged.' : 'The selected cells are no longer marked as inputs.')
    return areas.length
  }

  private async snapshotOf(signoff: SignOff): Promise<Snapshot | null> {
    const record = await findSignedVersion(signoff, this.docKey())
    if (!record) return null
    try {
      return JSON.parse(record.data) as Snapshot
    } catch {
      return null
    }
  }

  /** Builds the change report and writes it (sheet, optional notebook page) as one undo step. */
  async createReport(request: ReportRequest): Promise<{ report: ChangeReport; written: WrittenReport } | null> {
    const workbook = this.api.getActiveWorkbook()
    const state = this.state()
    const from = state.signoffs[request.from]
    const to = request.to === 'now' ? null : state.signoffs[request.to]
    if (!workbook || !from || (request.to !== 'now' && !to)) {
      this.say('Choose the sign-off the report starts from.', 'error')
      return null
    }
    if (to && to.at <= from.at) {
      this.say('The report must end after it starts: choose a later sign-off (or Now).', 'error')
      return null
    }
    this.busy = true
    this.changed()
    try {
      await this.refreshHash()
      const unitId = workbook.getId()
      const before = await this.snapshotOf(from)
      let after: Snapshot | null = to ? await this.snapshotOf(to) : (workbook.save() as unknown as Snapshot)
      if (!after) {
        this.say(`The signed version of "${to!.label}" is not on this computer; reporting up to now instead.`)
        after = workbook.save() as unknown as Snapshot
      }
      const name = (s: SignOff) => `${s.label} (${s.role}, ${s.reviewer})`
      const report = buildChangeReport({
        before,
        after,
        from: { label: name(from), at: from.at, signoff: from },
        to: to ? { label: name(to), at: to.at, signoff: to } : { label: 'Now', at: Date.now() },
        state,
        keyOutputs: state.settings.keyOutputs,
        excludeSheets: state.settings.reportSheets,
        statusOf: (s) => this.statusOf(s),
      })
      const written = this.tracker.suspend(() => writeReport(this.injector, unitId, reportCells(report), { notebook: request.notebook, title: `Change Report: ${from.label} → ${to ? to.label : 'now'}` }))
      this.store.set(unitId, 'settings', { ...this.store.get(unitId).settings, reportSheets: [...this.store.get(unitId).settings.reportSheets, written.sheetId].slice(-100) })
      this.say(`Wrote the "${written.sheetName}" sheet${written.notebookId ? ' and a notebook page (View › Notebook)' : ''}: ${report.inputs.length} input change(s), ${report.formulas.length} formula change(s), ${report.outputs.length} key output(s).`)
      if (request.pdf) getPrintActions()?.open('pdf')
      return { report, written }
    } catch (error) {
      this.say(error instanceof Error ? error.message : String(error), 'error')
      return null
    } finally {
      this.busy = false
      this.changed()
    }
  }

  /** Selects a logged cell (its sheet must still exist). */
  goTo(row: LogRow): void {
    const workbook = this.api.getActiveWorkbook()
    const sheet = workbook?.getSheetBySheetId(row.sheetId)
    if (!workbook || !sheet) return
    workbook.setActiveSheet(sheet)
    sheet.getRange(row.a1).activate()
  }

  dispose(): void {
    clearTimeout(this.hashTimer)
    this.offs.forEach((off) => off())
    const root = this.root
    this.root = null
    if (root) queueMicrotask(() => root.unmount())
    this.element?.remove()
  }
}

export interface AuditTrailRuntime {
  controller: AuditTrailController
  askReason(unitId: string, edit: InputEdit): void
  dispose(): void
}

export function startAuditTrail(api: FUniver, injector: Injector, store: AuditTrailStore, tracker: InputTracker): AuditTrailRuntime {
  const controller = new AuditTrailController(api, injector, store, tracker)
  return {
    controller,
    askReason: (unitId, edit) => controller.askReason(unitId, edit),
    dispose: () => controller.dispose(),
  }
}
