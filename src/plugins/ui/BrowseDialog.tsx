/**
 * Developer › Plugins ▾ › Browse Plugins…: the curated directory bundled with the app
 * (src/plugins/directory/). Search, a category filter, details with the permissions in plain
 * words, and Install / Update / Remove with versions. Install and Update fetch the package from
 * this app, check it against the bundled index (size, SHA-256, id, version, permissions), then
 * show the same consent step as installing from a file; an update that asks for more
 * permissions marks them "(new)". Nothing is fetched from other sites.
 */
import { useEffect, useId, useRef, useState } from 'react'
import { useEscapeToClose } from '../../app/use-escape'
import { DIRECTORY_CATEGORIES, type DirectoryCategory, type DirectoryEntry, directoryState, filterEntries } from '../directory/directory'
import type { PluginManager, PrepareResult } from '../manager'
import { functionPrefix, PERMISSION_INFO } from '../manifest'
import { Consent, PermissionChips } from './ManagerDialog'

const kb = (bytes: number) => `${(bytes / 1024).toFixed(1)} KB`

function Entry({ manager, entry, onInstall, busy }: { manager: PluginManager; entry: DirectoryEntry; onInstall(entry: DirectoryEntry): void; busy: boolean }) {
  const id = useId()
  const [open, setOpen] = useState(false)
  const installed = manager.installedManifest(entry.id)
  const state = directoryState(entry, installed)
  const installedEntry = manager.entries().find((e) => e.manifest.id === entry.id && e.status !== 'shadowed')
  const prefix = functionPrefix(entry.id) ?? ''
  return (
    <li className="pl-item" aria-labelledby={`${id}-name`} data-directory-plugin={entry.id}>
      <div className="pl-item__head">
        <h3 id={`${id}-name`}>{entry.name} <span className="pl-version">{entry.version}</span></h3>
        <span className="pl-badge">{entry.category}</span>
        {state.kind === 'installed' && <span className="pl-status">Installed</span>}
        {state.kind === 'update' && <span className="pl-status pl-status--update">Update available</span>}
        {state.kind === 'newer' && <span className="pl-status">Version {state.version} installed</span>}
      </div>
      <p className="pl-meta">By {entry.author} · {entry.id}</p>
      <p>{entry.description}</p>
      <PermissionChips permissions={entry.permissions} added={state.kind === 'update' ? state.addedPermissions : []} />
      <div className="pl-controls">
        <button type="button" aria-expanded={open} aria-controls={`${id}-details`} onClick={() => setOpen((o) => !o)}>{open ? 'Hide details' : 'Details'}</button>
        {state.kind === 'available' && <button type="button" className="pl-primary" disabled={busy} aria-label={`Install ${entry.name}`} onClick={() => onInstall(entry)}>Install</button>}
        {state.kind === 'update' && <button type="button" className="pl-primary" disabled={busy} aria-label={`Update ${entry.name} from ${state.from} to ${state.to}`} onClick={() => onInstall(entry)}>Update {state.from} → {state.to}</button>}
        {installedEntry && state.kind !== 'available' && (
          <button type="button" className="pl-danger" disabled={busy} aria-label={`Remove ${entry.name}`} onClick={() => void manager.remove(installedEntry.key)}>Remove</button>
        )}
      </div>
      {open && (
        <div id={`${id}-details`} className="pl-details">
          <h4>It asks to</h4>
          {entry.permissions.length ? (
            <ul className="pl-perm-details">
              {entry.permissions.map((p) => <li key={p} className={PERMISSION_INFO[p].sensitive ? 'pl-perm--sensitive' : undefined}><strong>{PERMISSION_INFO[p].label}:</strong> {PERMISSION_INFO[p].detail}</li>)}
            </ul>
          ) : <p className="pl-note">No permissions: it can only calculate its functions.</p>}
          <dl className="pl-facts">
            {entry.functions.length > 0 && <><dt>Functions</dt><dd>{entry.functions.map((f) => `${prefix}.${f}`).join(', ')}</dd></>}
            {entry.commands.length > 0 && <><dt>Buttons</dt><dd>{entry.commands.join(', ')}</dd></>}
            {entry.panels.length > 0 && <><dt>Panels</dt><dd>{entry.panels.join(', ')}</dd></>}
            <dt>Version</dt><dd>{entry.version}{installed ? ` (installed: ${installed.version})` : ''}</dd>
            <dt>Size</dt><dd>{kb(entry.size)}</dd>
            <dt>SHA-256</dt><dd className="pl-hash">{entry.sha256}</dd>
          </dl>
        </div>
      )}
    </li>
  )
}

export function BrowseDialog({ manager }: { manager: PluginManager }) {
  const id = useId()
  const dialogRef = useRef<HTMLDivElement>(null)
  const [query, setQuery] = useState('')
  const [category, setCategory] = useState<DirectoryCategory | 'All'>('All')
  const [pending, setPending] = useState<Extract<PrepareResult, { ok: true }> | null>(null)
  const [busy, setBusy] = useState(false)
  const [errors, setErrors] = useState<string[]>([])
  const [status, setStatus] = useState<string | null>(null)
  const close = () => manager.closeBrowser()
  useEscapeToClose(close)
  useEffect(() => {
    const before = document.activeElement as HTMLElement | null
    const timer = setTimeout(() => dialogRef.current?.querySelector<HTMLElement>('[data-autofocus]')?.focus(), 30)
    return () => {
      clearTimeout(timer)
      if (before?.isConnected) before.focus()
    }
  }, [])
  const entries = filterEntries(manager.directory(), query, category)

  const install = async (entry: DirectoryEntry) => {
    setBusy(true)
    setErrors([])
    setStatus(null)
    const result = await manager.prepareFromDirectory(entry.id)
    setBusy(false)
    if (!result.ok) setErrors(result.errors.slice(0, 6))
    else setPending(result)
  }

  return (
    <div className="pl-overlay" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) close() }}>
      <div ref={dialogRef} className="pl-dialog pl-dialog--browse" role="dialog" aria-modal="true" aria-labelledby={`${id}-title`}>
        <div className="pl-head">
          <h2 id={`${id}-title`}>Browse Plugins</h2>
          <button type="button" className="pl-close" aria-label="Close" onClick={close}>✕</button>
        </div>
        <div className="pl-body">
          {pending ? (
            <Consent manager={manager} manifest={pending.manifest} plans={pending.plans} origin={pending.origin} onDone={(message) => { setPending(null); setStatus(message) }} />
          ) : (
            <>
              <p className="pl-note">Plugins made by Spreadsheet App and shipped with it. Each is checked against the app's own list (SHA-256) before it is installed, runs in its own sandbox and can do only what you allow.</p>
              <div className="pl-filters">
                <label className="pl-search">
                  <span>Search</span>
                  <input type="search" value={query} data-autofocus placeholder="Name, function or description" onChange={(e) => setQuery(e.target.value)} />
                </label>
                <div className="pl-categories" role="group" aria-label="Category">
                  {(['All', ...DIRECTORY_CATEGORIES] as const).map((c) => (
                    <button key={c} type="button" aria-pressed={category === c} className={category === c ? 'pl-category pl-category--on' : 'pl-category'} onClick={() => setCategory(c)}>{c}</button>
                  ))}
                </div>
              </div>
              {status && <p className="pl-success" role="status">{status}</p>}
              {errors.length > 0 && (
                <div className="pl-error" role="alert">
                  <ul>{errors.map((e, i) => <li key={i}>{e}</li>)}</ul>
                </div>
              )}
              {entries.length ? (
                <ul className="pl-list" aria-label="Plugins in the directory">
                  {entries.map((entry) => <Entry key={entry.id} manager={manager} entry={entry} busy={busy} onInstall={(e) => void install(e)} />)}
                </ul>
              ) : (
                <p className="pl-empty">No plugins match.</p>
              )}
              <div className="pl-actions">
                <button type="button" onClick={() => manager.openManager()}>Manage installed plugins…</button>
              </div>
            </>
          )}
        </div>
      </div>
    </div>
  )
}
