/**
 * Finance › Budget dialogs (lazy chunk): Set Up Budget (name and sections), Owner Templates
 * (create, then save each owner's file), Import Submissions (pick returned files, see what each
 * one changes, apply), Review Sections (approve, reject with a comment, lock, unlock).
 * Modal frames from src/workbook/ui/common (Escape closes, focus starts inside, full screen on a
 * phone). Everything from the workbook and from returned files is rendered as text.
 */
import type { FUniver, IWorkbookData } from '@univerjs/presets'
import { useId, useState, useSyncExternalStore } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { saveFileAs } from '../../../app/files'
import { decodeFile, encodeFile, FileReport } from '../../../io'
import type { KeyedResourceStore } from '../../../util/keyed-resource'
import { Dialog } from '../../../workbook/ui/common'
import '../../../workbook/ui/workbook.css'
import { injectorOf } from '../../blocks/common'
import {
  canApprove, canLock, canReject, canUnlock, LIMITS, lockedEditText, NOT_SECURITY, parseAreaA1, type Section, STATUS_TEXT, type SubmissionCheck,
} from '../model'
import { BudgetService, type TemplateFile } from '../service'
import './budgets.css'

export type BudgetDialogKind = 'setup' | 'templates' | 'import' | 'review'

export interface ImportItem {
  name: string
  check?: SubmissionCheck
  error?: string
  applied?: boolean
  /** Decoded workbook (kept to apply after the preview). */
  data?: Partial<IWorkbookData>
}

export class BudgetController {
  readonly service: BudgetService
  dialog: BudgetDialogKind | null = null
  files: TemplateFile[] = []
  imports: ImportItem[] = []
  busy = false
  private root: Root | null = null
  private element: HTMLElement | null = null
  private version = 0
  private readonly listeners = new Set<() => void>()
  private returnFocus: HTMLElement | null = null
  private readonly unsubscribe: () => void

  constructor(readonly api: FUniver, store: KeyedResourceStore<unknown>) {
    this.service = new BudgetService(injectorOf(api), { store })
    this.unsubscribe = store.subscribe(() => this.changed())
  }

  readonly subscribe = (listener: () => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  readonly getVersion = () => this.version

  changed(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  unitId(): string {
    const workbook = this.api.getActiveWorkbook()
    if (!workbook) throw new Error('No workbook is open.')
    return workbook.getId()
  }

  open(kind: BudgetDialogKind): void {
    if (!this.root) {
      this.element = document.createElement('div')
      this.element.className = 'bud-root'
      document.body.appendChild(this.element)
      this.root = createRoot(this.element)
      this.root.render(<DialogHost controller={this} />)
    }
    if (!this.dialog) this.returnFocus = document.activeElement instanceof HTMLElement ? document.activeElement : null
    if (kind === 'import' && this.dialog !== 'import') this.imports = []
    this.dialog = kind
    this.changed()
  }

  close = (): void => {
    this.dialog = null
    this.changed()
    const back = this.returnFocus
    this.returnFocus = null
    setTimeout(() => back?.focus?.(), 0)
  }

  notify(content: string, type: 'success' | 'warning' | 'error' = 'success'): void {
    this.api.showMessage({ content, type: type as never, duration: 5000 })
  }

  /** The selection as a section area (A1) and its sheet. */
  selection(): { sheetId: string; a1: string } | null {
    const sheet = this.api.getActiveWorkbook()?.getActiveSheet()
    const range = sheet?.getSelection()?.getActiveRange()
    if (!sheet || !range) return null
    return { sheetId: sheet.getSheetId(), a1: range.getA1Notation() }
  }

  async createTemplates(owners: string[]): Promise<TemplateFile[]> {
    this.files = await this.service.createTemplates(this.unitId(), owners)
    this.changed()
    return this.files
  }

  async templateBytes(file: TemplateFile, format: 'sheet' | 'xlsx'): Promise<Uint8Array> {
    return encodeFile(format, file.workbook, { report: new FileReport() })
  }

  async saveTemplate(file: TemplateFile, format: 'sheet' | 'xlsx'): Promise<string | null> {
    const saved = await saveFileAs(file.baseName, await this.templateBytes(file, format), format)
    return saved?.name ?? null
  }

  /** Reads returned files and checks each one (nothing changes yet). */
  async addFiles(files: Array<{ name: string; bytes: Uint8Array }>): Promise<void> {
    this.busy = true
    this.changed()
    try {
      for (const file of files.slice(0, 50)) {
        const item: ImportItem = { name: file.name.slice(0, 120) }
        this.imports.push(item)
        try {
          if (file.bytes.length > LIMITS.fileBytes) throw new Error(`${item.name} is larger than ${LIMITS.fileBytes / 1024 / 1024} MB.`)
          if (!/\.(sheet|xlsx)$/i.test(file.name)) throw new Error(`${item.name} is not a .sheet or .xlsx file.`)
          item.data = await decodeFile(file.name, file.bytes, { report: new FileReport() })
          item.check = await this.service.check(this.unitId(), file.name, item.data)
        } catch (error) {
          item.error = error instanceof Error ? error.message : String(error)
        }
        this.changed()
      }
    } finally {
      this.busy = false
      this.changed()
    }
  }

  async apply(item: ImportItem): Promise<void> {
    if (!item.data || !item.check?.ok) return
    // Checked again against the budget as it is now.
    const check = await this.service.check(this.unitId(), item.name, item.data)
    item.check = check
    if (!check.ok) {
      this.changed()
      return
    }
    await this.service.applySubmission(this.unitId(), check, item.name)
    item.applied = true
    this.notify(`${check.template!.owner}'s submission was imported: ${check.changes.length} cell${check.changes.length === 1 ? '' : 's'} changed.`)
    this.changed()
  }

  dispose(): void {
    this.unsubscribe()
    this.root?.unmount()
    this.element?.remove()
    this.service.dispose()
  }
}

type Props = { controller: BudgetController }

function DialogHost({ controller }: Props) {
  useSyncExternalStore(controller.subscribe, controller.getVersion)
  switch (controller.dialog) {
    case 'setup': return <SetupDialog controller={controller} />
    case 'templates': return <TemplatesDialog controller={controller} />
    case 'import': return <ImportDialog controller={controller} />
    case 'review': return <ReviewDialog controller={controller} />
    default: return null
  }
}

function useAction(): [string | null, boolean, (action: () => Promise<unknown>) => Promise<boolean>] {
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const run = async (action: () => Promise<unknown>) => {
    setBusy(true)
    setError(null)
    try {
      await action()
      return true
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e))
      return false
    } finally {
      setBusy(false)
    }
  }
  return [error, busy, run]
}

function Field({ label, hint, children }: { label: string; hint?: string; children: (id: string, describedBy?: string) => React.ReactNode }) {
  const id = useId()
  return (
    <div className="bud-field">
      <label htmlFor={id}>{label}</label>
      {children(id, hint ? `${id}-hint` : undefined)}
      {hint && <span id={`${id}-hint`} className="wb-muted bud-hint">{hint}</span>}
    </div>
  )
}

const when = (ms?: number) => (ms ? new Date(ms).toLocaleString([], { month: 'short', day: 'numeric', hour: '2-digit', minute: '2-digit' }) : '')
const num = (v: number | null) => (v === null ? '(blank)' : v.toLocaleString(undefined, { maximumFractionDigits: 4 }))

function NoBudget({ controller }: Props) {
  return (
    <Dialog title="Budget" onClose={controller.close} className="bud-dialog" footer={<button type="button" onClick={controller.close}>Close</button>}>
      <p>This workbook is not a budget yet. Use Finance › Budget › Set Up Budget… first.</p>
    </Dialog>
  )
}

// ------------------------------------------------------------------ set up

function SetupDialog({ controller }: Props) {
  const unitId = controller.unitId()
  const svc = controller.service
  const budget = svc.budget(unitId)
  const sections = svc.sections(unitId)
  const picked = controller.selection()
  const sheets = (controller.api.getActiveWorkbook()?.getSheets() ?? []).filter((s) => s.getSheetId() !== budget?.statusSheetId).map((s) => ({ id: s.getSheetId(), name: s.getSheetName() }))
  const [name, setName] = useState(budget?.name ?? 'Budget')
  const [section, setSection] = useState(() => ({
    name: '', owner: '', due: '', range: picked && picked.sheetId !== budget?.statusSheetId ? picked.a1 : '', reference: '',
    sheetId: sheets.find((s) => s.id === picked?.sheetId)?.id ?? sheets[0]?.id ?? '',
  }))
  const [error, busy, run] = useAction()
  const sheetName = (id: string) => controller.api.getActiveWorkbook()?.getSheetBySheetId(id)?.getSheetName() ?? '?'
  const ids = { sheet: useId() }

  const add = () => run(async () => {
    const area = parseAreaA1(section.range.replace(/^.*!/, ''))
    if (!area) throw new Error('Write the section’s cells as a range such as B9:M10.')
    const referenceRows = section.reference.split(/[,\s]+/).filter(Boolean).map((r) => Number(r) - 1)
    if (referenceRows.some((r) => !Number.isInteger(r) || r < 0)) throw new Error('Write reference rows as row numbers, e.g. 17, 18.')
    await svc.addSection(unitId, { name: section.name, owner: section.owner, sheetId: section.sheetId, area, due: section.due || undefined, referenceRows })
    setSection({ ...section, name: '', range: '', reference: '' })
  })

  return (
    <Dialog
      title={budget ? `Budget: ${budget.name}` : 'Set Up Budget'}
      onClose={controller.close}
      className="bud-dialog"
      footer={<button type="button" onClick={controller.close}>Close</button>}
    >
      <div className="bud-stack">
        <div className="bud-row">
          <Field label="Budget name">{(id) => <input id={id} value={name} maxLength={80} onChange={(e) => setName(e.target.value)} />}</Field>
          <button type="button" className={budget ? '' : 'bud-primary'} disabled={busy || !name.trim()} onClick={() => run(() => svc.setUp(unitId, name))}>{budget ? 'Rename' : 'Set up budget'}</button>
        </div>
        {budget && (
          <>
            <fieldset className="bud-fieldset">
              <legend>Add a section</legend>
              <p className="wb-muted bud-hint">Select the owner’s input rows under the timeline, in its period columns, then name the section and its owner.</p>
              <div className="bud-row">
                <Field label="Section">{(id) => <input id={id} value={section.name} maxLength={80} onChange={(e) => setSection({ ...section, name: e.target.value })} />}</Field>
                <Field label="Owner">{(id) => <input id={id} value={section.owner} maxLength={80} onChange={(e) => setSection({ ...section, owner: e.target.value })} />}</Field>
                <Field label="Due (optional)">{(id) => <input id={id} type="date" value={section.due} onChange={(e) => setSection({ ...section, due: e.target.value })} />}</Field>
              </div>
              <div className="bud-row">
                <div className="bud-field">
                  <label htmlFor={ids.sheet}>Sheet</label>
                  <select id={ids.sheet} value={section.sheetId} onChange={(e) => setSection({ ...section, sheetId: e.target.value })}>
                    {sheets.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
                  </select>
                </div>
                <Field label="Input cells">{(id) => (
                  <span className="bud-inline">
                    <input id={id} value={section.range} placeholder="B9:M10" onChange={(e) => setSection({ ...section, range: e.target.value })} />
                    <button type="button" onClick={() => {
                      const at = controller.selection()
                      if (at && at.sheetId !== budget.statusSheetId) setSection({ ...section, range: at.a1, sheetId: at.sheetId })
                    }}>Use selection</button>
                  </span>
                )}</Field>
                <Field label="Reference rows (optional)" hint="Row numbers copied read-only, e.g. last year's actuals">{(id, hint) => <input id={id} aria-describedby={hint} value={section.reference} placeholder="17" onChange={(e) => setSection({ ...section, reference: e.target.value })} />}</Field>
              </div>
              <div className="bud-actions"><button type="button" className="bud-primary" disabled={busy || !section.name.trim() || !section.owner.trim()} onClick={add}>Add section</button></div>
            </fieldset>
            <table className="wb-table bud-table">
              <caption className="bud-caption">Sections ({sections.length})</caption>
              <thead><tr><th scope="col">Section</th><th scope="col">Owner</th><th scope="col">Cells</th><th scope="col">Due</th><th scope="col">Status</th><th scope="col"><span className="bud-sr">Actions</span></th></tr></thead>
              <tbody>
                {sections.map((s) => (
                  <tr key={s.id}>
                    <td>{s.name}</td>
                    <td>{s.owner}</td>
                    <td>{sheetName(s.sheetId)}!{areaText(s)}</td>
                    <td>{s.due ?? ''}</td>
                    <td>{STATUS_TEXT[s.status]}</td>
                    <td><button type="button" disabled={busy} aria-label={`Remove section ${s.name}`} onClick={() => run(() => svc.removeSection(unitId, s.id))}>Remove</button></td>
                  </tr>
                ))}
                {!sections.length && <tr><td colSpan={6} className="wb-muted">No sections yet.</td></tr>}
              </tbody>
            </table>
          </>
        )}
        <div className="wb-error" role="alert">{error ?? ''}</div>
      </div>
    </Dialog>
  )
}

function areaText(s: Section): string {
  const col = (c: number) => {
    let n = c + 1
    let out = ''
    while (n > 0) {
      out = String.fromCharCode(65 + ((n - 1) % 26)) + out
      n = Math.floor((n - 1) / 26)
    }
    return out
  }
  return `${col(s.area.startColumn)}${s.area.startRow + 1}:${col(s.area.endColumn)}${s.area.endRow + 1}`
}

// ------------------------------------------------------------------ templates

function TemplatesDialog({ controller }: Props) {
  const unitId = controller.unitId()
  const svc = controller.service
  const budget = svc.budget(unitId)
  const owners = svc.owners(unitId)
  const [chosen, setChosen] = useState<Set<string>>(() => new Set(owners))
  const [error, busy, run] = useAction()
  const [saved, setSaved] = useState<Record<string, string>>({})
  if (!budget) return <NoBudget controller={controller} />
  const sectionsOf = (owner: string) => svc.sections(unitId).filter((s) => s.owner.toLowerCase() === owner.toLowerCase())
  const save = (file: TemplateFile, format: 'sheet' | 'xlsx') => run(async () => {
    const name = await controller.saveTemplate(file, format)
    if (name) setSaved((s) => ({ ...s, [`${file.token}.${format}`]: name }))
  })
  return (
    <Dialog title="Owner Templates" onClose={controller.close} className="bud-dialog" footer={<button type="button" onClick={controller.close}>Close</button>}>
      <div className="bud-stack">
        <p>Each owner gets one file with only their sections, the timeline’s periods, reference rows and instructions. Only their input cells can be edited. Send the files yourself (e-mail, shared folder); nothing is sent from here.</p>
        <p className="wb-muted bud-hint">{NOT_SECURITY}</p>
        {!controller.files.length ? (
          <>
            <fieldset className="bud-fieldset">
              <legend>Owners</legend>
              {owners.map((owner) => (
                <label key={owner} className="wb-row">
                  <input type="checkbox" checked={chosen.has(owner)} onChange={(e) => setChosen((set) => {
                    const next = new Set(set)
                    if (e.target.checked) next.add(owner)
                    else next.delete(owner)
                    return next
                  })} />
                  {owner} ({sectionsOf(owner).map((s) => s.name).join(', ')})
                </label>
              ))}
              {!owners.length && <p className="wb-muted">Add sections first (Finance › Budget › Set Up Budget…).</p>}
            </fieldset>
            <div className="bud-actions"><button type="button" className="bud-primary" disabled={busy || !chosen.size} onClick={() => run(() => controller.createTemplates([...chosen]))}>Create templates</button></div>
          </>
        ) : (
          <table className="wb-table bud-table">
            <caption className="bud-caption">Templates ready: save each file, then send it to its owner</caption>
            <thead><tr><th scope="col">Owner</th><th scope="col">Sections</th><th scope="col">Spreadsheet (.sheet)</th><th scope="col">Excel (.xlsx)</th></tr></thead>
            <tbody>
              {controller.files.map((file) => (
                <tr key={file.token}>
                  <td>{file.owner}</td>
                  <td>{file.sectionIds.map((id) => svc.section(unitId, id)?.name ?? '?').join(', ')}</td>
                  {(['sheet', 'xlsx'] as const).map((format) => (
                    <td key={format}>
                      <button type="button" disabled={busy} aria-label={`Save .${format}… for ${file.owner}`} onClick={() => save(file, format)}>Save .{format}…</button>
                      {saved[`${file.token}.${format}`] && <span className="bud-saved"> Saved as {saved[`${file.token}.${format}`]}</span>}
                    </td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        )}
        <div className="wb-error" role="alert">{error ?? ''}</div>
      </div>
    </Dialog>
  )
}

// ------------------------------------------------------------------ import

function ImportDialog({ controller }: Props) {
  const unitId = controller.unitId()
  const svc = controller.service
  const [error, busy, run] = useAction()
  const inputId = useId()
  if (!svc.budget(unitId)) return <NoBudget controller={controller} />
  const pick = (list: FileList | null) => run(async () => {
    const files = await Promise.all([...(list ?? [])].map(async (file) => ({ name: file.name, bytes: new Uint8Array(await file.arrayBuffer()) })))
    await controller.addFiles(files)
  })
  const sectionName = (id: string) => svc.section(unitId, id)?.name ?? id
  return (
    <Dialog title="Import Submissions" onClose={controller.close} className="bud-dialog bud-dialog--wide" footer={<button type="button" onClick={controller.close}>Close</button>}>
      <div className="bud-stack">
        <p>Choose the files the owners sent back (.sheet or .xlsx). Each one is checked against the template it came from; nothing changes until you apply it.</p>
        <div className="bud-row">
          <label htmlFor={inputId}>Returned files</label>
          <input id={inputId} type="file" multiple accept=".sheet,.xlsx" disabled={busy || controller.busy} onChange={(e) => {
            void pick(e.target.files)
            e.target.value = ''
          }} />
          {(busy || controller.busy) && <span className="wb-muted" role="status">Checking…</span>}
        </div>
        {controller.imports.map((item, i) => (
          <section key={i} className="bud-import" aria-label={`Submission ${item.name}`}>
            <h3 className="bud-import__title">{item.name}</h3>
            {item.error && <p className="wb-error">{item.error}</p>}
            {item.check && !item.check.ok && <p className="wb-error" role="alert">Refused: {item.check.refused}</p>}
            {item.check?.ok && (
              <>
                <p>
                  From {item.check.template!.owner} for {item.check.template!.sectionIds.map(sectionName).join(', ')}: {item.check.changes.length} cell{item.check.changes.length === 1 ? '' : 's'} change.
                  {item.applied && <strong className="bud-ok"> Applied.</strong>}
                </p>
                {item.check.lockedEdits.length > 0 && (
                  <div className="bud-warn" role="note">
                    <strong>{item.check.lockedEdits.length} locked cell{item.check.lockedEdits.length === 1 ? ' was' : 's were'} edited in the file</strong> (ignored; the budget's own cells stay):
                    <ul>{item.check.lockedEdits.slice(0, 20).map((edit, j) => <li key={j}>{lockedEditText(edit)}</li>)}</ul>
                  </div>
                )}
                {item.check.problems.length > 0 && <ul className="bud-warn">{item.check.problems.slice(0, 20).map((p, j) => <li key={j}>{p}</li>)}</ul>}
                {item.check.changes.length > 0 && (
                  <div className="bud-scroll">
                    <table className="wb-table bud-table">
                      <caption className="bud-caption">Changes (old → new)</caption>
                      <thead><tr><th scope="col">Section</th><th scope="col">Line</th><th scope="col">Period</th><th scope="col">Old</th><th scope="col">New</th></tr></thead>
                      <tbody>
                        {item.check.changes.slice(0, 300).map((c, j) => (
                          <tr key={j}><td>{sectionName(c.sectionId)}</td><td>{c.label}</td><td>{c.period}</td><td className="bud-num">{num(c.old)}</td><td className="bud-num">{num(c.new)}</td></tr>
                        ))}
                      </tbody>
                    </table>
                    {item.check.changes.length > 300 && <p className="wb-muted">…and {item.check.changes.length - 300} more.</p>}
                  </div>
                )}
                {!item.applied && <div className="bud-actions"><button type="button" className="bud-primary" disabled={busy} onClick={() => run(() => controller.apply(item))}>Apply {item.check.template!.owner}'s submission</button></div>}
              </>
            )}
          </section>
        ))}
        <div className="wb-error" role="alert">{error ?? ''}</div>
      </div>
    </Dialog>
  )
}

// ------------------------------------------------------------------ review

function ReviewDialog({ controller }: Props) {
  const unitId = controller.unitId()
  const svc = controller.service
  const [error, busy, run] = useAction()
  const [rejecting, setRejecting] = useState<string | null>(null)
  const [comment, setComment] = useState('')
  const commentId = useId()
  const budget = svc.budget(unitId)
  if (!budget) return <NoBudget controller={controller} />
  const sections = svc.sections(unitId)
  const approved = sections.filter((s) => s.status === 'approved' || s.status === 'locked').length
  return (
    <Dialog title={`Review Sections: ${budget.name}`} onClose={controller.close} className="bud-dialog bud-dialog--wide" footer={<button type="button" onClick={controller.close}>Close</button>}>
      <div className="bud-stack">
        <p><strong>{approved} of {sections.length} approved.</strong> Locking an approved section protects its cells; it records who locked it and when.</p>
        <div className="bud-scroll">
          <table className="wb-table bud-table">
            <thead><tr><th scope="col">Section</th><th scope="col">Owner</th><th scope="col">Status</th><th scope="col">Last submission</th><th scope="col">Signed</th><th scope="col">Comment</th><th scope="col"><span className="bud-sr">Actions</span></th></tr></thead>
            <tbody>
              {sections.map((s) => (
                <tr key={s.id}>
                  <td>{s.name}</td>
                  <td>{s.owner}</td>
                  <td><span className={`bud-status bud-status--${s.status}`}>{STATUS_TEXT[s.status]}</span></td>
                  <td>{when(s.lastSubmittedAt)}</td>
                  <td>{s.locked ? `Locked by ${s.locked.by.name}, ${when(s.locked.at)}` : s.approved ? `Approved by ${s.approved.by.name}, ${when(s.approved.at)}` : ''}</td>
                  <td>{s.comment ?? ''}</td>
                  <td className="bud-buttons">
                    {canApprove(s) && <button type="button" disabled={busy} aria-label={`Approve ${s.name}`} onClick={() => run(() => svc.approve(unitId, s.id))}>Approve</button>}
                    {canReject(s) && <button type="button" disabled={busy} aria-label={`Reject ${s.name}`} onClick={() => { setRejecting(s.id); setComment('') }}>Reject…</button>}
                    {canLock(s) && <button type="button" disabled={busy} aria-label={`Lock ${s.name}`} onClick={() => run(() => svc.lock(unitId, s.id))}>Lock</button>}
                    {canUnlock(s) && <button type="button" disabled={busy} aria-label={`Unlock ${s.name}`} onClick={() => run(() => svc.unlock(unitId, s.id))}>Unlock</button>}
                  </td>
                </tr>
              ))}
              {!sections.length && <tr><td colSpan={7} className="wb-muted">No sections yet.</td></tr>}
            </tbody>
          </table>
        </div>
        {rejecting && (
          <fieldset className="bud-fieldset">
            <legend>Reject “{svc.section(unitId, rejecting)?.name}”</legend>
            <label htmlFor={commentId}>Why (goes into the status sheet for the owner)</label>
            <textarea id={commentId} rows={2} maxLength={500} value={comment} onChange={(e) => setComment(e.target.value)} />
            <div className="bud-actions">
              <button type="button" onClick={() => setRejecting(null)}>Cancel</button>
              <button type="button" className="bud-primary" disabled={busy || !comment.trim()} onClick={async () => { if (await run(() => svc.reject(unitId, rejecting, comment))) setRejecting(null) }}>Reject</button>
            </div>
          </fieldset>
        )}
        <div className="wb-error" role="alert">{error ?? ''}</div>
      </div>
    </Dialog>
  )
}
