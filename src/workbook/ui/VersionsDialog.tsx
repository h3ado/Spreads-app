import type { IWorkbookData } from '@univerjs/presets'
import { useCallback, useEffect, useState } from 'react'
import { columnName } from '../../io/a1'
import { cellContent, diffWorkbooks, displayContent, type Snapshot, type SnapshotSheet, type WorkbookDiff } from '../diff'
import type { VersionRecord } from '../versions/feature'
import { Dialog, type DialogProps, formatSize, formatTime } from './common'

type Entry = Omit<VersionRecord, 'data'>
type Mode = { kind: 'list' } | { kind: 'preview'; entry: Entry; data: Partial<IWorkbookData> } | { kind: 'compare'; entry: Entry; diff: WorkbookDiff }

const KIND_LABEL: Record<VersionRecord['kind'], string> = { auto: 'Autosave', save: 'Saved', 'before-restore': 'Before restore', signoff: 'Signed off' }

export function VersionsDialog({ services }: DialogProps) {
  const { controller, versions } = services
  const [entries, setEntries] = useState<Entry[] | null>(null)
  const [error, setError] = useState<string | null>(null)
  const [mode, setMode] = useState<Mode>({ kind: 'list' })
  const [interval, setIntervalValue] = useState(versions.interval())
  const refresh = useCallback(() => {
    versions.list().then(setEntries, (e: unknown) => setError(e instanceof Error ? e.message : String(e)))
  }, [versions])
  useEffect(refresh, [refresh])
  const close = () => controller.close()

  const preview = async (entry: Entry) => {
    const data = await versions.load(entry.id)
    if (data) setMode({ kind: 'preview', entry, data })
  }
  const compare = async (entry: Entry) => {
    const data = await versions.load(entry.id)
    const current = versions.current()
    if (data && current) setMode({ kind: 'compare', entry, diff: diffWorkbooks(data as Snapshot, current as Snapshot) })
  }
  const restore = async (entry: Entry) => {
    if (!window.confirm(`Restore the version from ${formatTime(entry.savedAt)}? The current contents are kept as a “Before restore” version.`)) return
    if (await versions.restore(entry.id)) {
      controller.notify(`Restored the version from ${formatTime(entry.savedAt)}.`, 'success')
      close()
    }
  }
  const copy = async (entry: Entry) => {
    if (await versions.openAsCopy(entry.id, `${entry.name} (${formatTime(entry.savedAt)})`)) close()
  }
  const saveNow = async () => {
    await versions.autosave(true)
    refresh()
  }

  if (mode.kind === 'preview') {
    return (
      <Dialog title={`Preview: ${formatTime(mode.entry.savedAt)} (read-only)`} onClose={close} footer={<><button type="button" onClick={() => setMode({ kind: 'list' })}>Back</button><button type="button" onClick={() => void copy(mode.entry)}>Open as Copy</button><button type="button" className="wb-primary" onClick={() => void restore(mode.entry)}>Restore</button></>}>
        <SnapshotPreview data={mode.data} />
      </Dialog>
    )
  }
  if (mode.kind === 'compare') {
    return (
      <Dialog title={`Compare: ${formatTime(mode.entry.savedAt)} → now`} onClose={close} footer={<><button type="button" onClick={() => setMode({ kind: 'list' })}>Back</button><button type="button" className="wb-primary" onClick={() => void restore(mode.entry)}>Restore this version</button></>}>
        <DiffView diff={mode.diff} />
      </Dialog>
    )
  }
  return (
    <Dialog title="Version History" onClose={close} footer={(
      <>
        <label className="wb-row" style={{ marginRight: 'auto' }}>
          Autosave every
          <select value={interval} onChange={(event) => {
            const seconds = Number(event.target.value)
            versions.setInterval(seconds)
            setIntervalValue(seconds)
          }}>
            {[0, 10, 30, 60, 120, 300].map((s) => <option key={s} value={s}>{s === 0 ? 'never' : s < 60 ? `${s} s` : `${s / 60} min`}</option>)}
          </select>
        </label>
        <button type="button" onClick={() => void saveNow()}>Save a version now</button>
        <button type="button" onClick={close}>Close</button>
      </>
    )}>
      <div className="wb-muted" style={{ marginBottom: 8 }}>Versions of this document kept in this browser: every autosave from the last hour, then one per hour for a day, then one per day (50 at most).</div>
      {error && <div className="wb-error">{error}</div>}
      <div className="wb-list" style={{ minWidth: 'min(620px, 82vw)' }}>
        {entries && !entries.length && <div className="wb-list__item wb-muted">No versions yet. Versions are kept as you work (autosave) and each time you save.</div>}
        {entries?.map((entry) => (
          <div key={entry.id} className="wb-list__item">
            <span className="wb-list__grow">
              <strong>{formatTime(entry.savedAt)}</strong> <span className="wb-muted">· {KIND_LABEL[entry.kind]}{entry.branch ? ` · branch ${entry.branchName ?? entry.branch}` : ''}{entry.label ? ` · ${entry.label}` : ''} · {formatSize(entry.size)}</span>
            </span>
            <button type="button" className="wb-link" onClick={() => void preview(entry)}>Preview</button>
            <button type="button" className="wb-link" onClick={() => void compare(entry)}>Compare</button>
            <button type="button" className="wb-link" onClick={() => void copy(entry)}>Open as Copy</button>
            <button type="button" className="wb-link" onClick={() => void restore(entry)}>Restore</button>
          </div>
        ))}
      </div>
    </Dialog>
  )
}

const PREVIEW_ROWS = 60
const PREVIEW_COLUMNS = 16

export function SnapshotPreview({ data }: { data: Partial<IWorkbookData> }) {
  const order = (data.sheetOrder ?? Object.keys(data.sheets ?? {})).filter((id) => data.sheets?.[id])
  const [sheetId, setSheetId] = useState(order[0])
  const sheet = sheetId ? (data.sheets?.[sheetId] as SnapshotSheet | undefined) : undefined
  const rows = Object.keys(sheet?.cellData ?? {}).map(Number)
  const maxRow = Math.min(PREVIEW_ROWS, Math.max(10, ...rows.map((r) => r + 1)))
  let maxColumn = 6
  for (const columns of Object.values(sheet?.cellData ?? {})) for (const c of Object.keys(columns ?? {})) maxColumn = Math.max(maxColumn, Number(c) + 1)
  maxColumn = Math.min(PREVIEW_COLUMNS, maxColumn)
  return (
    <div>
      <div className="wb-tabs" role="tablist">
        {order.map((id) => <button key={id} type="button" role="tab" aria-selected={id === sheetId} onClick={() => setSheetId(id)}>{data.sheets?.[id]?.name ?? id}</button>)}
      </div>
      <table className="wb-table">
        <thead><tr><th />{Array.from({ length: maxColumn }, (_, c) => <th key={c}>{columnName(c)}</th>)}</tr></thead>
        <tbody>
          {Array.from({ length: maxRow }, (_, r) => (
            <tr key={r}>
              <th>{r + 1}</th>
              {Array.from({ length: maxColumn }, (_, c) => {
                const content = cellContent(sheet?.cellData?.[r]?.[c])
                const value = content?.value
                return <td key={c} title={content?.formula ?? undefined}>{value === null || value === undefined ? (content?.formula ? '…' : '') : typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : String(value)}</td>
              })}
            </tr>
          ))}
        </tbody>
      </table>
      <div className="wb-muted" style={{ marginTop: 6 }}>Values as saved in the version; the first {PREVIEW_ROWS} rows and {PREVIEW_COLUMNS} columns are shown.</div>
    </div>
  )
}

export function DiffView({ diff }: { diff: WorkbookDiff }) {
  if (diff.identical) return <div className="wb-muted">No differences in cell values or formulas.</div>
  return (
    <div style={{ minWidth: 'min(680px, 82vw)' }}>
      <div style={{ marginBottom: 8 }}>
        <span className="wb-diff--changed">{diff.counts.changed} changed</span> · <span className="wb-diff--added">{diff.counts.added} added</span> · <span className="wb-diff--removed">{diff.counts.removed} removed</span>
      </div>
      {diff.sheets.filter((sheet) => sheet.status !== 'unchanged').map((sheet) => (
        <section key={sheet.sheetId} style={{ marginBottom: 12 }}>
          <div className="wb-section-title">
            {sheet.name}
            {sheet.previousName && ` (was ${sheet.previousName})`}
            {sheet.status === 'added' && ' (new sheet)'}
            {sheet.status === 'removed' && ' (sheet removed)'}
          </div>
          {sheet.changes.length > 0 && (
            <table className="wb-table" style={{ width: '100%' }}>
              <thead><tr><th>Cell</th><th>Change</th><th>Version</th><th>Now</th></tr></thead>
              <tbody>
                {sheet.changes.map((change) => (
                  <tr key={change.address}>
                    <td>{change.address}</td>
                    <td className={`wb-diff--${change.kind}`}>{change.kind}{change.kind === 'changed' ? (change.formulaChanged ? ' (formula)' : ' (value)') : ''}</td>
                    <td title={displayContent(change.before)}>{displayContent(change.before, change.kind === 'changed' && !change.formulaChanged)}</td>
                    <td title={displayContent(change.after)}>{displayContent(change.after, change.kind === 'changed' && !change.formulaChanged)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          )}
          {sheet.truncated && <div className="wb-muted">Only the first {sheet.changes.length} changes are listed.</div>}
        </section>
      ))}
    </div>
  )
}

export function RecoveryDialog({ services, savedAt, name, restore, discard }: DialogProps & { savedAt: number; name: string; restore: () => void; discard: () => void }) {
  const { controller } = services
  return (
    <Dialog title="Recover unsaved work?" onClose={() => controller.close()} footer={<><button type="button" onClick={() => { discard(); controller.close() }}>Discard</button><button type="button" onClick={() => controller.close()}>Later</button><button type="button" className="wb-primary" onClick={() => { restore(); controller.close() }}>Recover</button></>}>
      <p>“{name}” has changes from {formatTime(savedAt)} that were never saved (the tab was closed or crashed).</p>
      <p className="wb-muted">Recover opens them as an unsaved workbook. “Later” keeps the copy; it also stays in Version History.</p>
    </Dialog>
  )
}
