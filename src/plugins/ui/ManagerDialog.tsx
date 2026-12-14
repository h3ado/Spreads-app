/**
 * Developer › Plugins…: install from a file (with a consent step listing the permissions in
 * plain language, network and write highlighted), and the installed plugins with their
 * permissions, status, enabled switch, network choice, Reload and Remove.
 */
import { useEffect, useId, useRef, useState } from 'react'
import { useEscapeToClose } from '../../app/use-escape'
import type { PluginEntry, PluginManager, PluginScope, PrepareResult } from '../manager'
import { PERMISSION_INFO, type PluginManifest, type PluginPermission } from '../manifest'
import type { InstallPlan } from '../permissions'

const STATUS: Record<PluginEntry['status'], string> = {
  running: 'Running',
  loading: 'Starting…',
  stopped: 'Stopped',
  disabled: 'Turned off',
  waiting: 'Waiting for your approval',
  shadowed: 'Not used (also installed for you)',
}

export function PermissionChips({ permissions, added = [] }: { permissions: readonly PluginPermission[]; added?: readonly PluginPermission[] }) {
  if (!permissions.length) return <p className="pl-note">Asks for no permissions: it can only calculate its functions.</p>
  return (
    <ul className="pl-chips" aria-label="Permissions">
      {permissions.map((p) => {
        const info = PERMISSION_INFO[p]
        return (
          <li key={p} className={`pl-chip${info.sensitive ? ' pl-chip--sensitive' : ''}`} title={info.detail}>
            {info.sensitive && <span className="pl-chip__mark" aria-hidden="true">!</span>}
            {info.label}
            {added.includes(p) && <span className="pl-chip__new"> (new)</span>}
          </li>
        )
      })}
    </ul>
  )
}

function planProblem(plan: InstallPlan | null): string | null {
  if (!plan) return 'Open a workbook first.'
  return plan.kind === 'same' || plan.kind === 'downgrade' || plan.kind === 'conflict' ? plan.message : null
}

function Consent({ manager, manifest, plans, onDone }: { manager: PluginManager; manifest: PluginManifest; plans: Extract<PrepareResult, { ok: true }>['plans']; onDone(message: string | null): void }) {
  const id = useId()
  const [scope, setScope] = useState<PluginScope>(planProblem(plans.user) && !planProblem(plans.workbook) ? 'workbook' : 'user')
  const [network, setNetwork] = useState(false)
  const [remember, setRemember] = useState(false)
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState<string | null>(null)
  const plan = scope === 'user' ? plans.user : plans.workbook
  const problem = planProblem(plan)
  const added = plan?.kind === 'update' ? plan.added : []
  const asksNetwork = manifest.permissions.includes('network')
  const install = async () => {
    setBusy(true)
    setError(null)
    const message = await manager.install(manifest, scope, { network: asksNetwork && network, remember: asksNetwork && network && remember })
    setBusy(false)
    if (message) setError(message)
    else onDone(`${manifest.name} ${manifest.version} ${plan?.kind === 'update' ? 'updated' : 'installed'}.`)
  }
  return (
    <section className="pl-consent" aria-labelledby={`${id}-title`}>
      <h3 id={`${id}-title`}>{plan?.kind === 'update' ? `Update “${manifest.name}” from ${plan.from} to ${manifest.version}?` : `Install “${manifest.name}” ${manifest.version}?`}</h3>
      <p className="pl-meta">{manifest.author ? `By ${manifest.author} · ` : ''}{manifest.id}</p>
      <p>{manifest.description}</p>
      <h4>It asks to</h4>
      <PermissionChips permissions={manifest.permissions} added={added} />
      <ul className="pl-perm-details">
        {manifest.permissions.map((p) => (
          <li key={p} className={PERMISSION_INFO[p].sensitive ? 'pl-perm--sensitive' : undefined}><strong>{PERMISSION_INFO[p].label}:</strong> {PERMISSION_INFO[p].detail}</li>
        ))}
      </ul>
      {plan?.kind === 'update' && plan.added.length > 0 && <p className="pl-warning" role="note">This version asks for more than the one installed. Install it only if you trust it with the new permissions.</p>}
      {manifest.contributes.functions.length > 0 && <p className="pl-note">Adds {manifest.contributes.functions.length} function{manifest.contributes.functions.length === 1 ? '' : 's'}.</p>}
      <fieldset className="pl-scope">
        <legend>Install for</legend>
        <label><input type="radio" name={`${id}-scope`} checked={scope === 'user'} onChange={() => setScope('user')} /> Me, in every workbook (kept in this browser)</label>
        <label><input type="radio" name={`${id}-scope`} checked={scope === 'workbook'} disabled={!plans.workbook} onChange={() => setScope('workbook')} /> This workbook only (saved with it; others who open it are asked first)</label>
      </fieldset>
      {asksNetwork && (
        <fieldset className="pl-scope">
          <legend>Internet</legend>
          <label><input type="checkbox" checked={network} onChange={(e) => setNetwork(e.target.checked)} /> Allow it to use the internet now (this session)</label>
          <label><input type="checkbox" checked={remember} disabled={!network} onChange={(e) => setRemember(e.target.checked)} /> Remember for this plugin version in this browser</label>
        </fieldset>
      )}
      {(problem || error) && <p className="pl-error" role="alert">{error ?? problem}</p>}
      <div className="pl-actions">
        <button type="button" onClick={() => onDone(null)}>Cancel</button>
        <button type="button" className="pl-primary" disabled={busy || !!problem} onClick={() => void install()}>{plan?.kind === 'update' ? 'Update' : 'Install'}</button>
      </div>
    </section>
  )
}

function Installed({ manager, entry }: { manager: PluginManager; entry: PluginEntry }) {
  const id = useId()
  const m = entry.manifest
  const canOpenPanels = (entry.status === 'running') && m.permissions.includes('ui')
  return (
    <li className="pl-item" aria-labelledby={`${id}-name`} data-plugin={m.id}>
      <div className="pl-item__head">
        <h3 id={`${id}-name`}>{m.name} <span className="pl-version">{m.version}</span></h3>
        <span className="pl-badge">{entry.scope === 'user' ? 'For you' : 'This workbook'}</span>
        <span className={`pl-status pl-status--${entry.status}`}>{STATUS[entry.status]}</span>
      </div>
      <p className="pl-meta">{m.author ? `By ${m.author} · ` : ''}{m.id}</p>
      <p>{m.description}</p>
      <PermissionChips permissions={m.permissions} />
      {entry.functions.length > 0 && <p className="pl-note">Functions: {entry.functions.join(', ')}</p>}
      {entry.clashes.length > 0 && <p className="pl-error">Not added (the name is taken): {entry.clashes.join(', ')}</p>}
      {entry.error && <p className="pl-error">{entry.error}</p>}
      <div className="pl-controls">
        <label className="pl-switch"><input type="checkbox" role="switch" checked={entry.enabled} disabled={entry.status === 'shadowed'} onChange={(e) => void manager.setEnabled(entry.key, e.target.checked)} /> Enabled</label>
        {entry.network.requested && entry.status !== 'shadowed' && (
          <>
            <label className="pl-switch"><input type="checkbox" checked={entry.network.allowed} onChange={(e) => void manager.setNetwork(entry.key, e.target.checked, false)} /> Internet this session</label>
            <label className="pl-switch"><input type="checkbox" checked={entry.network.remembered} disabled={!entry.network.allowed} onChange={(e) => void manager.setNetwork(entry.key, true, e.target.checked)} /> Remember for this version</label>
          </>
        )}
        {entry.status === 'waiting' && <button type="button" onClick={() => manager.approveWorkbook()}>Enable plugins</button>}
        {canOpenPanels && m.contributes.panels.map((p) => (
          <button key={p.id} type="button" onClick={() => { manager.closeManager(); void manager.openPanel(entry.key, p.id) }}>Open {p.title}</button>
        ))}
        <button type="button" disabled={!entry.enabled || entry.status === 'waiting' || entry.status === 'shadowed'} onClick={() => void manager.reload(entry.key)}>Reload</button>
        <button type="button" className="pl-danger" onClick={() => void manager.remove(entry.key)} aria-label={`Remove ${m.name}`}>Remove</button>
      </div>
    </li>
  )
}

export function ManagerDialog({ manager }: { manager: PluginManager }) {
  const id = useId()
  const dialogRef = useRef<HTMLDivElement>(null)
  const fileRef = useRef<HTMLInputElement>(null)
  const [pending, setPending] = useState<Extract<PrepareResult, { ok: true }> | null>(null)
  const [errors, setErrors] = useState<string[]>([])
  const [status, setStatus] = useState<string | null>(null)
  const close = () => manager.closeManager()
  useEscapeToClose(close)
  useEffect(() => {
    const before = document.activeElement as HTMLElement | null
    const timer = setTimeout(() => dialogRef.current?.querySelector<HTMLElement>('[data-autofocus]')?.focus(), 30)
    return () => {
      clearTimeout(timer)
      if (before?.isConnected) before.focus()
    }
  }, [])
  const entries = manager.entries()

  const onFile = async (file: File | undefined) => {
    if (!file) return
    setErrors([])
    setStatus(null)
    const result = await manager.prepare(await file.text())
    if (fileRef.current) fileRef.current.value = ''
    if (!result.ok) setErrors(result.errors.slice(0, 12))
    else setPending(result)
  }

  return (
    <div className="pl-overlay" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) close() }}>
      <div ref={dialogRef} className="pl-dialog" role="dialog" aria-modal="true" aria-labelledby={`${id}-title`}>
        <div className="pl-head">
          <h2 id={`${id}-title`}>Plugins</h2>
          <button type="button" className="pl-close" aria-label="Close" onClick={close}>✕</button>
        </div>
        <div className="pl-body">
          {pending ? (
            <Consent manager={manager} manifest={pending.manifest} plans={pending.plans} onDone={(message) => { setPending(null); setStatus(message) }} />
          ) : (
            <>
              <p className="pl-note">Plugins add functions, commands and panels. Each runs in its own sandbox and can do only what you allow.</p>
              <div className="pl-actions pl-actions--start">
                <button type="button" className="pl-primary" data-autofocus onClick={() => fileRef.current?.click()}>Install from file…</button>
                <input ref={fileRef} type="file" accept=".json,application/json" hidden aria-label="Plugin file" onChange={(e) => void onFile(e.target.files?.[0])} />
              </div>
              {status && <p className="pl-success" role="status">{status}</p>}
              {errors.length > 0 && (
                <div className="pl-error" role="alert">
                  <p>This file cannot be installed:</p>
                  <ul>{errors.map((e, i) => <li key={i}>{e}</li>)}</ul>
                </div>
              )}
              {entries.length ? (
                <ul className="pl-list" aria-label="Installed plugins">
                  {entries.map((entry) => <Installed key={entry.key} manager={manager} entry={entry} />)}
                </ul>
              ) : (
                <p className="pl-empty">No plugins installed.</p>
              )}
            </>
          )}
        </div>
      </div>
    </div>
  )
}
