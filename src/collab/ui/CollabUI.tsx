/**
 * Collaboration UI in the app bar: connection status pill, avatars of the people
 * in the workbook (and which sheet they are on), mention notifications, the
 * signed-in user, and the Sign in / Share / Open Shared dialogs. Internet mode's
 * parts (InternetUI.tsx) load only when shown.
 */
import { lazy, Suspense, useEffect, useState, useSyncExternalStore } from 'react'
import type { DocSummary, NetworkInfo, SessionInfo, ShareLinkInfo } from '../api'
import { collabApi } from '../api'
import type { Peer } from '../client'
import { getCollab, onCollabChange } from '../current'
import { qrSvg } from '../qr'
import type { CollabController, CollabState } from '../session'
import { DESKTOP_SETTINGS, isDesktop } from '../../app/files'
import './collab.css'

const InternetShareForm = lazy(() => import('./InternetUI').then((m) => ({ default: m.InternetShareForm })))
const InternetManage = lazy(() => import('./InternetUI').then((m) => ({ default: m.InternetManage })))
const RelayJoinDialog = lazy(() => import('./InternetUI').then((m) => ({ default: m.RelayJoinDialog })))
const loading = <p className="cb-muted">Loading…</p>

const noop = () => () => {}
const empty = (): CollabState | null => null

function useCollab(): [CollabController | null, CollabState | null] {
  const controller = useSyncExternalStore(onCollabChange, getCollab)
  const state = useSyncExternalStore(controller ? (l) => controller.subscribe(l) : noop, controller ? controller.getState : empty)
  return [controller, state]
}

const initial = (name: string) => name.trim().slice(0, 1).toUpperCase() || '?'
const message = (error: unknown) => (error instanceof Error ? error.message : String(error))

export function Avatar({ name, color, title, small }: { name: string; color: string; title?: string; small?: boolean }) {
  return <span className={`cb-avatar${small ? ' cb-avatar--small' : ''}`} style={{ background: color }} title={title ?? name} aria-label={title ?? name}>{initial(name)}</span>
}

/** Status pill, avatars, notifications and user: rendered inside the app bar. */
export function CollabBar({ sheetNameOf }: { sheetNameOf: (sheetId: string) => string | null }) {
  const [controller, state] = useCollab()
  const [bellOpen, setBellOpen] = useState(false)
  const [userOpen, setUserOpen] = useState(false)
  if (!controller || !state || !state.available) return null
  const status = state.status
  let pill: { text: string; tone: string; title: string } | null = null
  if (state.doc && status) {
    const waiting = status.waiting ? ` — ${status.waiting} change${status.waiting === 1 ? '' : 's'} waiting` : ''
    if (status.resyncing) pill = { text: 'Reloading shared version…', tone: 'warn', title: 'Reconciling with the server' }
    else if (status.connection === 'connected') pill = { text: status.waiting ? `Saving…` : 'Connected', tone: 'good', title: `Shared workbook, revision ${status.rev}` }
    else if (status.connection === 'offline') pill = { text: `Offline${waiting}`, tone: 'bad', title: 'No network. Keep editing: changes are sent when you are back online.' }
    else pill = { text: `${status.connection === 'connecting' ? 'Connecting' : 'Reconnecting'}…${waiting}`, tone: 'warn', title: 'Click to retry now' }
  }
  const byUser = new Map<string, Peer>()
  for (const peer of state.peers) if (!byUser.has(peer.user.id) && peer.user.id !== state.user?.id) byUser.set(peer.user.id, peer)
  return (
    <div className="cb-bar">
      {state.doc && <span className="cb-shared" title={`Shared workbook (${state.doc.role})`}>{state.doc.role === 'view' ? 'View only' : 'Shared'}</span>}
      {pill && <button type="button" className={`cb-pill cb-pill--${pill.tone}`} title={pill.title} onClick={() => controller.reconnectNow()} data-testid="collab-status">{pill.text}</button>}
      {state.doc && (
        <span className="cb-avatars" role="group" aria-label="People in this workbook">
          {[...byUser.values()].map((peer) => {
            const sheet = peer.sheetId ? sheetNameOf(peer.sheetId) : null
            return <Avatar key={peer.user.id} name={peer.user.name} color={peer.user.color} title={`${peer.user.name}${state.doc?.internet ? ' (not verified)' : ''}${peer.role === 'view' ? ' (viewing)' : ''}${sheet ? ` — on ${sheet}` : ''}`} />
          })}
        </span>
      )}
      {state.user && (
        <span className="cb-menu">
          <button type="button" className="cb-bell" title="Mentions" aria-label={`Mentions: ${state.notifications.length} unread`} onClick={() => setBellOpen((open) => !open)}>
            @{state.notifications.length > 0 && <span className="cb-badge" data-testid="collab-badge">{state.notifications.length}</span>}
          </button>
          {bellOpen && (
            <div className="cb-popup" role="menu" onMouseLeave={() => setBellOpen(false)}>
              {state.notifications.length === 0 && <p className="cb-muted">No new mentions.</p>}
              {state.notifications.map((n) => (
                <button key={n.id} type="button" role="menuitem" className="cb-note" onClick={() => { controller.reveal(n); controller.markRead([n.id]); setBellOpen(false) }}>
                  <Avatar name={n.from.name} color={n.from.color} small />
                  <span><b>{n.from.name}</b> mentioned you{n.ref ? ` at ${n.ref}` : ''}: {n.text}</span>
                </button>
              ))}
              {state.notifications.length > 0 && <button type="button" className="cb-link" onClick={() => controller.markRead(state.notifications.map((n) => n.id))}>Mark all read</button>}
            </div>
          )}
        </span>
      )}
      {state.user && (
        <span className="cb-menu">
          <button type="button" className="cb-me" onClick={() => setUserOpen((open) => !open)} title={`Signed in as ${state.user.name}${state.user.guest ? ' (guest)' : ''}`}>
            <Avatar name={state.user.name} color={state.user.color} small />
          </button>
          {userOpen && (
            <div className="cb-popup cb-popup--right" role="menu" onMouseLeave={() => setUserOpen(false)}>
              <p><b>{state.user.name}</b>{state.user.guest ? ' (guest)' : ''}</p>
              <label className="cb-row">Colour <input type="color" value={state.user.color} onChange={(e) => void controller.setColor(e.target.value)} /></label>
              {state.doc && <button type="button" role="menuitem" onClick={() => { controller.leave('You left the shared workbook; it stays open as a local copy.'); setUserOpen(false) }}>Leave shared workbook</button>}
              <button type="button" role="menuitem" onClick={() => { void controller.signOut(); setUserOpen(false) }}>Sign out</button>
            </div>
          )}
        </span>
      )}
      {state.notice && <span className={`cb-notice cb-notice--${state.notice.kind}`} role="status">{state.notice.text}</span>}
      {state.dialog === 'signin' && <SignInDialog controller={controller} />}
      {state.dialog === 'share' && <ShareDialog controller={controller} state={state} />}
      {state.dialog === 'open' && <OpenDialog controller={controller} />}
      {state.dialog === 'relay-join' && <Suspense fallback={null}><RelayJoinDialog controller={controller} state={state} /></Suspense>}
    </div>
  )
}

export function Modal({ title, onClose, children, wide }: { title: string; onClose: () => void; children: React.ReactNode; wide?: boolean }) {
  return (
    <div className="cb-modal" role="presentation" onMouseDown={(e) => { if (e.target === e.currentTarget) onClose() }}>
      <div className={`cb-modal__box${wide ? ' cb-modal__box--wide' : ''}`} role="dialog" aria-modal="true" aria-label={title} onKeyDown={(e) => { if (e.key === 'Escape') onClose() }}>
        <h2>{title}</h2>
        {children}
      </div>
    </div>
  )
}

function SignInDialog({ controller }: { controller: CollabController }) {
  const [mode, setMode] = useState<'guest' | 'login' | 'register'>('guest')
  const [name, setName] = useState('')
  const [password, setPassword] = useState('')
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const close = () => controller.openDialog(null)
  return (
    <Modal title="Sign in to collaborate" onClose={close}>
      <div className="cb-tabs" role="tablist">
        {(['guest', 'login', 'register'] as const).map((m) => <button key={m} type="button" role="tab" aria-selected={mode === m} className={mode === m ? 'cb-tab cb-tab--on' : 'cb-tab'} onClick={() => setMode(m)}>{m === 'guest' ? 'Guest' : m === 'login' ? 'Sign in' : 'Create account'}</button>)}
      </div>
      <form onSubmit={(e) => {
        e.preventDefault()
        setBusy(true)
        setError(null)
        const pass = password
        setPassword('')
        controller.signIn(mode, name, pass).catch((err) => setError(message(err))).finally(() => setBusy(false))
      }}>
        <p className="cb-muted">{mode === 'guest' ? 'A guest has a name only, on this computer. Others see it next to your cursor.' : 'Accounts are kept by the collaboration server on this computer; passwords are stored only as salted hashes.'}</p>
        <label className="cb-field">Name <input autoFocus value={name} maxLength={40} onChange={(e) => setName(e.target.value)} aria-label="Name" /></label>
        {mode !== 'guest' && <label className="cb-field">Password <input type="password" autoComplete={mode === 'register' ? 'new-password' : 'current-password'} value={password} onChange={(e) => setPassword(e.target.value)} aria-label="Password" /></label>}
        {error && <p className="cb-error" role="alert">{error}</p>}
        <div className="cb-actions">
          <button type="button" onClick={close}>Cancel</button>
          <button type="submit" className="cb-primary" disabled={busy || !name.trim() || (mode !== 'guest' && !password)}>{mode === 'register' ? 'Create account' : 'Continue'}</button>
        </div>
      </form>
    </Modal>
  )
}

function ShareDialog({ controller, state }: { controller: CollabController; state: CollabState }) {
  const close = () => controller.openDialog(null)
  const [name, setName] = useState(() => document.title.replace(/^• /, '').replace(/ – Spreads$/, '') || 'Shared workbook')
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const [links, setLinks] = useState<ShareLinkInfo[]>([])
  const [made, setMade] = useState<{ url: string; role: string } | null>(null)
  const [role, setRole] = useState<'view' | 'edit'>('edit')
  const [expiry, setExpiry] = useState<string>('')
  const [guests, setGuests] = useState(true)
  const [network, setNetwork] = useState<NetworkInfo | null>(null)
  const [sessions, setSessions] = useState<SessionInfo[] | null>(null)
  const [mode, setMode] = useState<'local' | 'internet'>('local')
  const doc = state.doc
  const owner = doc?.role === 'owner'
  const admin = !!network?.you.admin
  useEffect(() => {
    if (owner) controller.links().then(setLinks, (err) => setError(message(err)))
  }, [controller, owner, doc?.id])
  useEffect(() => {
    collabApi.network().then(setNetwork, () => setNetwork(null))
  }, [])
  // Owner controls: who is connected from which device, refreshed while the dialog is open.
  useEffect(() => {
    if (!admin || !doc) return
    const load = () => collabApi.sessions(doc.id).then((r) => setSessions(r.sessions), () => setSessions(null))
    void load()
    const timer = window.setInterval(load, 5000)
    return () => window.clearInterval(timer)
  }, [admin, doc?.id])
  if (!doc) {
    return (
      <Modal title="Share workbook" onClose={close} wide={mode === 'internet'}>
        <div className="cb-tabs" role="tablist" aria-label="Where to share">
          <button type="button" role="tab" aria-selected={mode === 'local'} className={mode === 'local' ? 'cb-tab cb-tab--on' : 'cb-tab'} onClick={() => setMode('local')}>This computer or network</button>
          <button type="button" role="tab" aria-selected={mode === 'internet'} className={mode === 'internet' ? 'cb-tab cb-tab--on' : 'cb-tab'} onClick={() => setMode('internet')}>Internet (your own relay server)</button>
        </div>
        {mode === 'internet' ? <Suspense fallback={loading}><InternetShareForm controller={controller} initialName={name} /></Suspense> : (
          <>
            <p className="cb-muted">Uploads this workbook to the collaboration server on this computer and opens it as a shared workbook. Others open it with a share link.</p>
            <NetworkStatus network={network} />
            <label className="cb-field">Name <input autoFocus value={name} onChange={(e) => setName(e.target.value)} aria-label="Shared workbook name" /></label>
            {error && <p className="cb-error" role="alert">{error}</p>}
            <div className="cb-actions">
              <button type="button" onClick={close}>Cancel</button>
              <button type="button" className="cb-primary" disabled={busy || !name.trim()} onClick={() => {
                setBusy(true)
                controller.share(name.trim()).then(() => controller.openDialog('share'), (err) => setError(message(err))).finally(() => setBusy(false))
              }}>Share</button>
            </div>
          </>
        )}
      </Modal>
    )
  }
  if (doc.internet) {
    return (
      <Modal title={`Share “${doc.name}”`} onClose={close} wide>
        <Suspense fallback={loading}><InternetManage controller={controller} state={state} /></Suspense>
      </Modal>
    )
  }
  return (
    <Modal title={`Share “${doc.name}”`} onClose={close} wide>
      <NetworkStatus network={network} />
      {!owner && <p className="cb-muted">You have {doc.role} access. Only the owner makes and revokes links.</p>}
      {owner && (
        <>
          <div className="cb-row">
            <label>Anyone with the link can <select value={role} onChange={(e) => setRole(e.target.value as 'view' | 'edit')} aria-label="Link role"><option value="edit">edit</option><option value="view">view</option></select></label>
            <label>Expires <select value={expiry} onChange={(e) => setExpiry(e.target.value)} aria-label="Link expiry"><option value="">never</option><option value="1">in 1 hour</option><option value="24">in 1 day</option><option value="168">in 7 days</option></select></label>
            {network?.lan && <label title="Whether someone on another device can join through this link as a new guest (or create an account). Off: only people who already have an account here."><input type="checkbox" checked={guests} onChange={(e) => setGuests(e.target.checked)} aria-label="New guests may join" /> new guests may join</label>}
            <button type="button" className="cb-primary" onClick={() => {
              controller.createLink(role, expiry ? Number(expiry) : null, guests).then(({ link, url }) => {
                setMade({ url, role: link.role })
                setLinks((all) => [...all, link])
                void navigator.clipboard?.writeText(url).catch(() => {})
              }, (err) => setError(message(err)))
            }}>Create link</button>
          </div>
          {made && (
            <div className="cb-made">
              <input readOnly value={made.url} aria-label="New share link" data-testid="collab-link" onFocus={(e) => e.currentTarget.select()} />
              <button type="button" onClick={() => void navigator.clipboard?.writeText(made.url)}>Copy</button>
              <p className="cb-muted">A {made.role} link. Copy it now: the server keeps only a hash of it, so it cannot be shown again.</p>
              {network?.lan && <QrCode text={made.url} />}
            </div>
          )}
          <h3>Links</h3>
          {links.length === 0 && <p className="cb-muted">No links yet.</p>}
          <ul className="cb-list">
            {links.map((link) => (
              <li key={link.id}>
                <span>{link.role === 'edit' ? 'Can edit' : 'Can view'} · …{link.hint} · made {new Date(link.created).toLocaleString()}{link.expires ? ` · expires ${new Date(link.expires).toLocaleString()}` : ''}{network?.lan && link.guests === false ? ' · no new guests' : ''}</span>
                {link.active ? <button type="button" onClick={() => controller.revokeLink(link.id).then(({ link: updated }) => setLinks((all) => all.map((l) => (l.id === updated.id ? updated : l))), (err) => setError(message(err)))}>Revoke</button> : <span className="cb-muted">{link.revoked ? 'revoked' : 'expired'}</span>}
              </li>
            ))}
          </ul>
        </>
      )}
      <h3>Connected now</h3>
      <ul className="cb-list" data-testid="collab-connected">
        {state.user && <li><span><Avatar name={state.user.name} color={state.user.color} small /> {state.user.name} (you) · {doc.role}</span></li>}
        {!sessions && state.peers.filter((p) => p.user.id !== state.user?.id).map((peer) => <li key={peer.sessionId}><span><Avatar name={peer.user.name} color={peer.user.color} small /> {peer.user.name} · {peer.role}</span></li>)}
        {sessions?.filter((s) => s.user.id !== state.user?.id).map((s) => (
          <li key={s.sessionId}>
            <span><Avatar name={s.user.name} color={s.user.color} small /> {s.user.name}{s.user.guest ? ' (guest)' : ''} · {s.role} · <span className="cb-muted" data-testid="collab-device">{s.local ? 'this computer' : s.address ?? 'unknown device'}</span></span>
            <button type="button" title="Disconnect this person and end their sign-in on that device. To keep them out, also revoke the link they used." onClick={() => {
              if (!window.confirm(`Disconnect ${s.user.name}${s.local ? '' : ` (${s.address})`}? Their sign-in on that device ends; revoke their link to keep them out.`)) return
              collabApi.kick(s.sessionId).then(() => setSessions((all) => all?.filter((x) => x.sessionId !== s.sessionId) ?? null), (err) => setError(message(err)))
            }}>Disconnect</button>
          </li>
        ))}
      </ul>
      {error && <p className="cb-error" role="alert">{error}</p>}
      <div className="cb-actions"><button type="button" onClick={close}>Done</button></div>
    </Modal>
  )
}

/** "Network access: on (192.168.x.x)" or "off — this computer only". Read-only: the network is opened only from the server's settings. */
function NetworkStatus({ network }: { network: NetworkInfo | null }) {
  const [help, setHelp] = useState(false)
  if (!network) return null
  if (!network.lan) {
    return (
      <div className="cb-network" data-testid="collab-network">
        <p><b>Network access:</b> off — this computer only. <button type="button" className="cb-link" onClick={() => setHelp((open) => !open)}>{help ? 'Hide' : 'How to share on your network'}</button></p>
        {help && (isDesktop
          ? <p className="cb-muted">Turn on <b>Share on my local network</b> in <b>{DESKTOP_SETTINGS}</b> (⌘,). Share links then work on other devices on the same Wi-Fi. The AI, market data, data connections and script network access stay on this computer. Turn it off there again to keep the app on this Mac only. Details: docs/collaboration.md, “Using it on your network”.</p>
          : <p className="cb-muted">Add <code>COLLAB_LAN=1</code> to <code>.env.local</code>, then start the app with <code>npm run dev:lan</code> (or <code>npm run serve:lan</code>). Share links then work on other devices on the same Wi-Fi. The AI, market data, data connections and script network access stay on this computer. Stop the server and start it with <code>npm run dev</code> to turn it off. Details: docs/collaboration.md, “Using it on your network”.</p>)}
      </div>
    )
  }
  return (
    <div className="cb-network cb-network--on" data-testid="collab-network">
      <p><b>Network access:</b> on ({network.bind}){network.tls ? ', HTTPS' : ''}{network.open ? ' — anyone on the network can open the app' : ' — share links are the invitations'}.</p>
      {network.urls && <p className="cb-muted">Other devices use {network.urls.map((url, i) => <span key={url}>{i ? ' or ' : ''}<code>{url}</code></span>)} with a share link. AI, market data, data connections and script network access stay on this computer.{network.tls ? '' : ' Plain HTTP: use only on a network you trust.'}</p>}
    </div>
  )
}

export function QrCode({ text }: { text: string }) {
  const svg = qrSvg(text)
  if (!svg) return null
  return <img className="cb-qr" src={`data:image/svg+xml;charset=utf-8,${encodeURIComponent(svg)}`} width={180} height={180} alt="QR code of the share link" data-testid="collab-qr" />
}

function OpenDialog({ controller }: { controller: CollabController }) {
  const close = () => controller.openDialog(null)
  const [docs, setDocs] = useState<DocSummary[] | null>(null)
  const [error, setError] = useState<string | null>(null)
  const [link, setLink] = useState('')
  useEffect(() => {
    collabApi.docs().then((r) => setDocs(r.docs), (err) => setError(message(err)))
  }, [])
  return (
    <Modal title="Open shared workbook" onClose={close} wide>
      {docs === null && !error && <p className="cb-muted">Loading…</p>}
      {docs?.length === 0 && <p className="cb-muted">No shared workbooks yet. Share one with File → Share…, or open a share link someone sent you.</p>}
      <ul className="cb-list">
        {docs?.map((doc) => (
          <li key={doc.id}>
            <span><b>{doc.name}</b> · {doc.role}{doc.owner ? ` · owner ${doc.owner.name}` : ''} · updated {new Date(doc.updated).toLocaleString()}{doc.connected ? ` · ${doc.connected} connected` : ''}</span>
            <span>
              <button type="button" className="cb-primary" onClick={() => { close(); void controller.open(doc.id).catch((err) => controller.notify(message(err), 'error')) }}>Open</button>
              {doc.role === 'owner' && <button type="button" onClick={() => {
                if (!window.confirm(`Delete the shared workbook “${doc.name}” from the server? Everyone loses access; this cannot be undone.`)) return
                collabApi.deleteDoc(doc.id).then(() => setDocs((all) => all?.filter((d) => d.id !== doc.id) ?? null), (err) => setError(message(err)))
              }}>Delete</button>}
            </span>
          </li>
        ))}
      </ul>
      <h3>Internet link</h3>
      <form className="cb-row" onSubmit={(e) => {
        e.preventDefault()
        const text = link.trim()
        const hash = text.includes('#') ? text.slice(text.indexOf('#') + 1) : text
        if (!new URLSearchParams(hash).has('relay')) {
          setError('That is not an internet share link (it has no relay address).')
          return
        }
        close()
        void controller.afterSignIn({ relay: hash })
      }}>
        <input className="cb-grow" value={link} onChange={(e) => setLink(e.target.value)} placeholder="Paste a link someone sent you" aria-label="Internet share link" spellCheck={false} autoComplete="off" />
        <button type="submit" disabled={!link.trim()}>Open link</button>
      </form>
      {error && <p className="cb-error" role="alert">{error}</p>}
      <div className="cb-actions"><button type="button" onClick={close}>Close</button></div>
    </Modal>
  )
}
