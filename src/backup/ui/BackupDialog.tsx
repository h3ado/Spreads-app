import { useCallback, useEffect, useId, useRef, useState, useSyncExternalStore } from 'react'
import { documentOpener } from '../../app/documents'
import { useEscapeToClose } from '../../app/use-escape'
import { loadBackupService } from '..'
import { type BackupKind, formatBytes } from '../layout'
import type { Problem } from '../manifest'
import type { BackupTab } from '../open'
import type { OpenedVersion, RestoreScan, RestoreVersion, RestoreWorkbook } from '../restore'
import { type BackupService, canPickFolder, statusLine } from '../service'
import { getBackupSettings, getBackupStatus, subscribeBackupSettings, subscribeBackupStatus } from '../settings'
import './backup.css'

/**
 * Help → Backup: choose the folder versions are backed up to, the switches, Back up now, and
 * Restore (list a backup folder's workbooks and versions, open one, or import them all into
 * Version History). A lazy chunk: the app shell loads it the first time it opens.
 */

const KIND_LABEL: Record<BackupKind, string> = { autosave: 'Autosave', save: 'Saved', recovery: 'Before restore', signed: 'Signed off' }
const when = (time: number) => new Date(time).toLocaleString(undefined, { dateStyle: 'medium', timeStyle: 'short' })

type Message = { kind: 'info' | 'error'; text: string } | null

export default function BackupDialog({ initialTab = 'backup', onClose, onOpened }: {
  initialTab?: BackupTab
  onClose: () => void
  /** Told after a version was opened as a new workbook. */
  onOpened?: (name: string) => void
}) {
  const [tab, setTab] = useState<BackupTab>(initialTab)
  const [service, setService] = useState<BackupService | null>(null)
  const settings = useSyncExternalStore(subscribeBackupSettings, getBackupSettings)
  const status = useSyncExternalStore(subscribeBackupStatus, getBackupStatus)
  const [busy, setBusy] = useState(false)
  const [message, setMessage] = useState<Message>(null)
  const [, setTick] = useState(0)
  const dialogRef = useRef<HTMLDivElement>(null)
  const id = useId()

  useEffect(() => {
    let live = true
    void loadBackupService().then(async (s) => {
      await s.start()
      if (live) setService(s)
    })
    // "2 min ago" moves on while the dialog is open.
    const timer = setInterval(() => setTick((n) => n + 1), 30_000)
    return () => {
      live = false
      clearInterval(timer)
    }
  }, [])

  useEscapeToClose(onClose)

  useEffect(() => {
    const before = document.activeElement as HTMLElement | null
    const focus = () => {
      const root = dialogRef.current
      if (!root || root.contains(document.activeElement)) return
      root.querySelector<HTMLElement>('[role=tab][aria-selected=true]')?.focus()
    }
    focus()
    const timers = [30, 150].map((ms) => setTimeout(focus, ms))
    return () => {
      timers.forEach(clearTimeout)
      if (before?.isConnected && before !== document.body) before.focus()
    }
  }, [])

  // Tab and Shift+Tab stay inside the dialog.
  const onKeyDown = (event: React.KeyboardEvent) => {
    if (event.key !== 'Tab') return
    const items = [...(dialogRef.current?.querySelectorAll<HTMLElement>('button:not([disabled]), input:not([disabled]), summary, [tabindex="0"]') ?? [])].filter((el) => el.offsetParent !== null)
    if (!items.length) return
    const first = items[0]
    const last = items[items.length - 1]
    if (event.shiftKey && document.activeElement === first) {
      event.preventDefault()
      last.focus()
    } else if (!event.shiftKey && document.activeElement === last) {
      event.preventDefault()
      first.focus()
    }
  }

  const run = useCallback(async (action: () => Promise<Message | void>) => {
    setBusy(true)
    setMessage(null)
    try {
      const result = await action()
      if (result) setMessage(result)
    } catch (error) {
      setMessage({ kind: 'error', text: error instanceof Error ? error.message : String(error) })
    } finally {
      setBusy(false)
    }
  }, [])

  return (
    <div className="bk-overlay" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) onClose() }}>
      <div ref={dialogRef} className="bk-dialog" role="dialog" aria-modal="true" aria-labelledby={`${id}-title`} onKeyDown={onKeyDown}>
        <div className="bk-head">
          <h2 id={`${id}-title`}>Backup</h2>
          <button type="button" className="bk-close" aria-label="Close" onClick={onClose}>✕</button>
        </div>
        <div className="bk-tabs" role="tablist" aria-label="Backup">
          <button type="button" role="tab" id={`${id}-tab-backup`} aria-selected={tab === 'backup'} aria-controls={`${id}-panel`} onClick={() => setTab('backup')}>Back up</button>
          <button type="button" role="tab" id={`${id}-tab-restore`} aria-selected={tab === 'restore'} aria-controls={`${id}-panel`} onClick={() => setTab('restore')}>Restore</button>
        </div>
        <div className="bk-body" id={`${id}-panel`} role="tabpanel" aria-labelledby={`${id}-tab-${tab}`}>
          {!service ? <p className="bk-note">Loading…</p> : tab === 'backup' ? (
            <BackupPanel service={service} busy={busy} run={run} settingsKey={JSON.stringify(settings)} statusKey={`${status.state}:${status.message ?? ''}`} />
          ) : (
            <RestorePanel service={service} busy={busy} run={run} onOpened={(name) => { onOpened?.(name); onClose() }} />
          )}
          <p className={`bk-message${message?.kind === 'error' ? ' bk-message--error' : ''}`} role="status">{message?.text}</p>
        </div>
      </div>
    </div>
  )
}

type Run = (action: () => Promise<Message | void>) => Promise<void>

function BackupPanel({ service, busy, run }: { service: BackupService; busy: boolean; run: Run; settingsKey: string; statusKey: string }) {
  const settings = getBackupSettings()
  const status = getBackupStatus()
  const text = statusLine()
  const supported = service.supported()
  const configured = !!settings.target
  const keepId = useId()

  return (
    <>
      <p className="bk-note">Every version in Version History is copied, as a .sheet file, to a folder you choose — for example in iCloud Drive or Dropbox — so you can restore it on another computer or after clearing this browser. Nothing is sent anywhere by the app.</p>
      {!supported ? (
        <div className="bk-unsupported" aria-disabled="true">
          <p><strong>Your browser can&apos;t write to folders; use the desktop app or Chrome/Edge.</strong></p>
          <p className="bk-note">You can still save every version as one .zip with the same layout, and restore from it later.</p>
          <button type="button" disabled={busy} onClick={() => void run(async () => {
            const name = await service.exportZip()
            return name ? { kind: 'info', text: `Saved ${name}.` } : undefined
          })}>Export all versions as .zip</button>
        </div>
      ) : (
        <>
          <div className="bk-folder">
            <span className="bk-folder__label">Folder</span>
            <span className="bk-folder__name" data-testid="backup-folder">{configured ? settings.folderName : 'None chosen'}</span>
            <button type="button" className={configured ? undefined : 'bk-primary'} disabled={busy} onClick={() => void run(async () => {
              if (await service.chooseFolder()) return { kind: 'info', text: 'Backing up to the chosen folder.' }
            })}>{configured ? 'Change folder…' : 'Choose backup folder…'}</button>
            {configured && service.isDesktop() && <button type="button" disabled={busy} onClick={() => void service.openFolder()}>Open folder</button>}
          </div>
          <label className="bk-row">
            <input type="checkbox" checked={configured && settings.auto} disabled={!configured || busy} onChange={(event) => service.setAuto(event.target.checked)} />
            <span>Back up automatically</span>
          </label>
          <div className="bk-row">
            <label htmlFor={keepId}>Keep at most</label>
            <input
              id={keepId}
              type="number"
              min={1}
              max={1000}
              className="bk-number"
              value={settings.keep}
              aria-describedby={`${keepId}-hint`}
              onChange={(event) => {
                const value = Number(event.target.value)
                if (Number.isFinite(value) && value >= 1) service.setKeep(value)
              }}
            />
            <span>versions per workbook in the folder</span>
          </div>
          <p className="bk-hint" id={`${keepId}-hint`}>Older autosaves go first; saved versions are deleted only past twice this number.</p>
          <div className={`bk-status bk-status--${text.kind}`} data-testid="backup-status">
            <span>{text.text}</span>
            {status.state === 'paused' && <button type="button" className="bk-primary" disabled={busy} onClick={() => void run(async () => { await service.reconnect() })}>Reconnect</button>}
          </div>
          <div className="bk-actions">
            <button type="button" disabled={!configured || busy || status.state === 'paused'} onClick={() => void run(async () => {
              if (await service.backupNow()) return { kind: 'info', text: 'Backed up.' }
            })}>Back up now</button>
            <button type="button" disabled={busy} onClick={() => void run(async () => {
              const name = await service.exportZip()
              return name ? { kind: 'info', text: `Saved ${name}.` } : undefined
            })}>Export all versions as .zip</button>
            {configured && <button type="button" disabled={busy} title="Stops backing up; the files already in the folder stay" onClick={() => void run(async () => {
              await service.forget()
              return { kind: 'info', text: 'Backups stopped. The files in the folder were kept.' }
            })}>Stop backing up</button>}
          </div>
        </>
      )}
    </>
  )
}

function RestorePanel({ service, busy, run, onOpened }: { service: BackupService; busy: boolean; run: Run; onOpened: (name: string) => void }) {
  const settings = getBackupSettings()
  const [scan, setScan] = useState<RestoreScan | null>(null)
  const [label, setLabel] = useState<string | null>(service.restoreLabel())
  const [selected, setSelected] = useState<string | null>(null)
  const [preview, setPreview] = useState<{ file: string; opened: OpenedVersion } | null>(null)
  const [fileProblems, setFileProblems] = useState<Problem[]>([])
  const zipInput = useRef<HTMLInputElement>(null)

  const load = async (source: () => Promise<string | null>) => {
    const name = await source()
    if (!name) return
    setLabel(name)
    setPreview(null)
    setFileProblems([])
    const result = await service.scan()
    setScan(result)
    setSelected(result.workbooks[0]?.folder ?? null)
    return result.workbooks.length ? undefined : { kind: 'error' as const, text: 'There are no backed-up workbooks in that folder.' }
  }

  const workbook = scan?.workbooks.find((w) => w.folder === selected) ?? null
  const report = (problem: Problem) => setFileProblems((list) => [...list.filter((p) => p.file !== problem.file), problem])

  const read = async (wb: RestoreWorkbook, version: RestoreVersion): Promise<OpenedVersion | null> => {
    try {
      return await service.readVersion(wb, version)
    } catch (error) {
      report({ file: (error as { file?: string }).file ?? `${wb.folder}/${version.file}`, message: error instanceof Error ? error.message : String(error) })
      return null
    }
  }

  const canPick = canPickFolder()
  const problems = [...(scan?.problems ?? []), ...fileProblems]

  return (
    <>
      <p className="bk-note">Restore from a backup folder (or a backup .zip): open any version as a new workbook, or add all of a workbook&apos;s versions to Version History.</p>
      <div className="bk-actions">
        {settings.target && <button type="button" disabled={busy} onClick={() => void run(() => load(() => service.pickRestoreFolder('configured')))}>Use backup folder</button>}
        {canPick && <button type="button" disabled={busy} onClick={() => void run(() => load(() => service.pickRestoreFolder('pick')))}>Choose folder…</button>}
        <button type="button" disabled={busy} onClick={() => zipInput.current?.click()}>Open a backup .zip…</button>
        <input
          ref={zipInput}
          type="file"
          accept=".zip,application/zip"
          hidden
          onChange={(event) => {
            const file = event.target.files?.[0]
            event.target.value = ''
            if (file) void run(() => load(async () => service.useRestoreZip(file.name, new Uint8Array(await file.arrayBuffer()))))
          }}
        />
      </div>
      {label && scan && (
        <div className="bk-restore">
          <p className="bk-note">{scan.workbooks.length} workbook{scan.workbooks.length === 1 ? '' : 's'} in “{label}”{scan.manifest ? ` (backed up by version ${scan.manifest.appVersion})` : ''}.</p>
          <div className="bk-columns">
            <ul className="bk-workbooks" aria-label="Backed-up workbooks">
              {scan.workbooks.map((wb) => (
                <li key={wb.folder}>
                  <button type="button" aria-pressed={wb.folder === selected} className={wb.folder === selected ? 'bk-selected' : undefined} onClick={() => { setSelected(wb.folder); setPreview(null) }}>
                    <span className="bk-wb__name">{wb.name}</span>
                    <span className="bk-wb__meta">{wb.versions.length} version{wb.versions.length === 1 ? '' : 's'}{wb.versions[0] ? ` · ${when(wb.versions[0].savedAt)}` : ''}</span>
                  </button>
                </li>
              ))}
            </ul>
            {workbook && (
              <div className="bk-versions">
                <div className="bk-row bk-row--spread">
                  <strong>{workbook.name}</strong>
                  <button type="button" disabled={busy} onClick={() => void run(async () => {
                    const result = await service.importAll(workbook)
                    result.problems.forEach(report)
                    return { kind: result.problems.length && !result.imported ? 'error' : 'info', text: `Imported ${result.imported} version${result.imported === 1 ? '' : 's'} into Version History${result.duplicates ? `; ${result.duplicates} already there` : ''}${result.problems.length ? `; ${result.problems.length} problem${result.problems.length === 1 ? '' : 's'} (listed below)` : ''}.` }
                  })}>Import all into Version History</button>
                </div>
                <table className="bk-table" aria-label={`Versions of ${workbook.name}`}>
                  <thead><tr><th scope="col">Date</th><th scope="col">Kind</th><th scope="col">Size</th><th scope="col"><span className="bk-sr">Actions</span></th></tr></thead>
                  <tbody>
                    {workbook.versions.map((version) => (
                      <tr key={version.file} className={preview?.file === version.file ? 'bk-selected' : undefined}>
                        <td>{when(version.savedAt)}{!version.indexed && <span className="bk-tag" title="This file is not listed in the workbook's index.json">not in index</span>}</td>
                        <td>{KIND_LABEL[version.kind]}</td>
                        <td>{version.size ? formatBytes(version.size) : '—'}</td>
                        <td className="bk-cell-actions">
                          <button type="button" disabled={busy} aria-label={`Preview the version from ${when(version.savedAt)}`} onClick={() => void run(async () => {
                            const opened = await read(workbook, version)
                            if (opened) setPreview({ file: version.file, opened })
                          })}>Preview</button>
                          <button type="button" disabled={busy} aria-label={`Open the version from ${when(version.savedAt)}`} onClick={() => void run(async () => {
                            const opened = await read(workbook, version)
                            if (!opened) return { kind: 'error', text: 'That version could not be opened (see the problems below).' }
                            const open = documentOpener()
                            const name = `${workbook.name} (backup ${when(version.savedAt)})`
                            if (open?.(opened.data, name, `Opened ${name} as a new, unsaved workbook`)) onOpened(name)
                          })}>Open this version</button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
                {preview && (
                  <div className="bk-preview" aria-label="Version details">
                    <div>{formatBytes(preview.opened.bytes)} · {preview.opened.sheets.length} sheet{preview.opened.sheets.length === 1 ? '' : 's'}: {preview.opened.sheets.join(', ')}</div>
                    {preview.opened.changed && <div className="bk-warn">This file was changed after it was backed up (its checksum differs from index.json).</div>}
                  </div>
                )}
              </div>
            )}
          </div>
        </div>
      )}
      {problems.length > 0 && (
        <details className="bk-problems" open={fileProblems.length > 0}>
          <summary>{problems.length} file{problems.length === 1 ? '' : 's'} skipped or with problems</summary>
          <ul aria-label="Backup problems">
            {problems.map((p, i) => <li key={`${p.file}-${i}`}><code>{p.file}</code>: {p.message}</li>)}
          </ul>
        </details>
      )}
    </>
  )
}
