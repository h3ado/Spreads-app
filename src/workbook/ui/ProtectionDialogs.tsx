import { useState } from 'react'
import { selectedRanges } from '../../audit/sheet'
import { sqrefOut } from '../../io/xlsx/ranges'
import { type AllowEditRange, allowedActions, SHEET_ACTIONS, type SheetAction } from '../protection/model'
import { Dialog, type DialogProps } from './common'

function useBusy() {
  const [busy, setBusy] = useState(false)
  const run = async (action: () => Promise<void>) => {
    setBusy(true)
    try {
      await action()
    } finally {
      setBusy(false)
    }
  }
  return [busy, run] as const
}

export function ProtectSheetDialog({ services }: DialogProps) {
  const { controller, protection } = services
  const fSheet = controller.api.getActiveWorkbook()?.getActiveSheet()
  const unitId = controller.unitId()
  const [allowed, setAllowed] = useState<Record<SheetAction, boolean>>(() => allowedActions(null))
  const [password, setPassword] = useState('')
  const [confirm, setConfirm] = useState('')
  const [error, setError] = useState<string | null>(null)
  const [busy, run] = useBusy()
  if (!fSheet || !unitId) return null
  const submit = () => run(async () => {
    if (password !== confirm) return setError('The passwords do not match.')
    await protection.protectSheet(unitId, fSheet.getSheetId(), allowed, password || undefined)
    controller.notify(`${fSheet.getSheetName()} is protected${password ? ' with a password' : ''}.`, 'success')
    controller.close()
  })
  return (
    <Dialog title={`Protect Sheet: ${fSheet.getSheetName()}`} onClose={() => controller.close()} footer={<><button type="button" onClick={() => controller.close()}>Cancel</button><button type="button" className="wb-primary" disabled={busy} onClick={() => void submit()}>{busy ? 'Protecting…' : 'OK'}</button></>}>
      <label className="wb-field">
        Password to unprotect sheet (optional)
        <input type="password" data-autofocus autoComplete="new-password" value={password} onChange={(event) => setPassword(event.target.value)} />
      </label>
      {password && (
        <label className="wb-field">
          Re-enter password
          <input type="password" autoComplete="new-password" value={confirm} onChange={(event) => setConfirm(event.target.value)} onKeyDown={(event) => event.key === 'Enter' && void submit()} />
        </label>
      )}
      <div className="wb-section-title">Allow all users of this worksheet to:</div>
      <div className="wb-checks">
        {SHEET_ACTIONS.map((action) => (
          <label key={action.attr} className="wb-row">
            <input type="checkbox" checked={allowed[action.attr]} onChange={(event) => setAllowed({ ...allowed, [action.attr]: event.target.checked })} />
            {action.label}
          </label>
        ))}
      </div>
      <div className="wb-muted">Locked cells cannot be changed while the sheet is protected. Unlock cells first with Review › Lock Cell. Only a hash of the password is kept (Excel’s SHA-512 format), never the password.</div>
      {error && <div className="wb-error">{error}</div>}
    </Dialog>
  )
}

export function ProtectWorkbookDialog({ services }: DialogProps) {
  const { controller, protection } = services
  const unitId = controller.unitId()
  const [password, setPassword] = useState('')
  const [confirm, setConfirm] = useState('')
  const [error, setError] = useState<string | null>(null)
  const [busy, run] = useBusy()
  if (!unitId) return null
  const submit = () => run(async () => {
    if (password !== confirm) return setError('The passwords do not match.')
    await protection.protectWorkbook(unitId, password || undefined)
    controller.notify('The workbook structure is protected: sheets cannot be added, deleted, renamed, moved or hidden.', 'success')
    controller.close()
  })
  return (
    <Dialog title="Protect Structure and Windows" onClose={() => controller.close()} footer={<><button type="button" onClick={() => controller.close()}>Cancel</button><button type="button" className="wb-primary" disabled={busy} onClick={() => void submit()}>{busy ? 'Protecting…' : 'OK'}</button></>}>
      <div className="wb-row" style={{ marginBottom: 10 }}><label><input type="checkbox" checked readOnly /> Structure</label></div>
      <label className="wb-field">
        Password (optional)
        <input type="password" data-autofocus autoComplete="new-password" value={password} onChange={(event) => setPassword(event.target.value)} />
      </label>
      {password && (
        <label className="wb-field">
          Re-enter password
          <input type="password" autoComplete="new-password" value={confirm} onChange={(event) => setConfirm(event.target.value)} onKeyDown={(event) => event.key === 'Enter' && void submit()} />
        </label>
      )}
      {error && <div className="wb-error">{error}</div>}
    </Dialog>
  )
}

export function PasswordDialog({ services, title, message, submit }: DialogProps & { title: string; message: string; submit: (password: string) => Promise<string | null> }) {
  const { controller } = services
  const [password, setPassword] = useState('')
  const [error, setError] = useState<string | null>(null)
  const [busy, run] = useBusy()
  const ok = () => run(async () => {
    const problem = await submit(password)
    if (problem) setError(problem)
    else controller.close()
  })
  return (
    <Dialog title={title} onClose={() => controller.close()} footer={<><button type="button" onClick={() => controller.close()}>Cancel</button><button type="button" className="wb-primary" disabled={busy} onClick={() => void ok()}>{busy ? 'Checking…' : 'OK'}</button></>}>
      <label className="wb-field">
        {message}
        <input type="password" data-autofocus autoComplete="off" value={password} onChange={(event) => setPassword(event.target.value)} onKeyDown={(event) => event.key === 'Enter' && void ok()} />
      </label>
      {error && <div className="wb-error">{error}</div>}
    </Dialog>
  )
}

type DraftRange = AllowEditRange & { password?: string }

export function AllowEditRangesDialog({ services }: DialogProps) {
  const { controller, protection } = services
  const unitId = controller.unitId()
  const fSheet = controller.api.getActiveWorkbook()?.getActiveSheet()
  const sheetId = fSheet?.getSheetId()
  const [ranges, setRanges] = useState<DraftRange[]>(() => (unitId && sheetId ? protection.sheet(unitId, sheetId).ranges.map((r) => ({ ...r })) : []))
  const [busy, run] = useBusy()
  if (!unitId || !sheetId || !fSheet) return null
  const protectedNow = protection.isSheetProtected(unitId, sheetId)
  const addSelection = () => {
    const sqref = sqrefOut(selectedRanges(controller.engine))
    if (!sqref) return
    let n = ranges.length + 1
    while (ranges.some((r) => r.name === `Range${n}`)) n++
    setRanges([...ranges, { name: `Range${n}`, sqref }])
  }
  const update = (i: number, patch: Partial<DraftRange>) => setRanges(ranges.map((r, j) => (j === i ? { ...r, ...patch } : r)))
  const save = () => run(async () => {
    await protection.setAllowEditRanges(unitId, sheetId, ranges.filter((r) => r.name.trim() && r.sqref.trim()))
    controller.notify('Allow-edit ranges saved.', 'success')
    controller.close()
  })
  return (
    <Dialog title={`Allow Edit Ranges: ${fSheet.getSheetName()}`} onClose={() => controller.close()} footer={(
      <>
        <button type="button" onClick={addSelection} style={{ marginRight: 'auto' }}>New from selection</button>
        {!protectedNow && <button type="button" onClick={() => controller.open({ kind: 'protectSheet' })}>Protect Sheet…</button>}
        <button type="button" onClick={() => controller.close()}>Cancel</button>
        <button type="button" className="wb-primary" disabled={busy} onClick={() => void save()}>{busy ? 'Saving…' : 'OK'}</button>
      </>
    )}>
      <div className="wb-muted" style={{ marginBottom: 8 }}>Ranges unlocked by a password when the sheet is protected (without a password, anyone can edit them).</div>
      <div className="wb-list">
        {!ranges.length && <div className="wb-list__item wb-muted">No ranges. Select cells and choose “New from selection”.</div>}
        {ranges.map((range, i) => (
          <div key={i} className="wb-list__item">
            <input aria-label="Title" value={range.name} onChange={(event) => update(i, { name: event.target.value })} style={{ width: 110 }} />
            <input aria-label="Refers to cells" value={range.sqref} onChange={(event) => update(i, { sqref: event.target.value.toUpperCase() })} style={{ width: 150 }} />
            <input aria-label="Range password" type="password" autoComplete="new-password" placeholder={range.hash ? 'Password set (type to change)' : 'Password (optional)'} value={range.password ?? ''} onChange={(event) => update(i, { password: event.target.value })} className="wb-list__grow" />
            {range.hash && !range.password && <button type="button" className="wb-link" onClick={() => update(i, { hash: undefined })}>Remove password</button>}
            <button type="button" className="wb-link" onClick={() => setRanges(ranges.filter((_, j) => j !== i))}>Delete</button>
          </div>
        ))}
      </div>
    </Dialog>
  )
}
