/**
 * Share… › Internet (your own relay server), the internet workbook's link manager and the
 * dialog for opening an internet link. Loaded only when one of them is shown
 * (React.lazy in CollabUI.tsx), together with src/collab/relay/.
 */
import { useEffect, useState } from 'react'
import { loadRelay, type CollabController, type CollabState } from '../session'
import { Avatar, Modal, QrCode } from './CollabUI'
import { DESKTOP_SETTINGS, isDesktop } from '../../app/files'

const message = (error: unknown) => (error instanceof Error ? error.message : String(error))
const hostOf = (url: string) => {
  try {
    return new URL(url).host
  } catch {
    return url
  }
}

/** How to run a relay: shown in Share… › Internet. */
function HowToRun() {
  return (
    <details className="cb-howto" data-testid="relay-howto">
      <summary>How to run your own relay server</summary>
      <p className="cb-muted">The relay is a small program in this app's folder. Run it on a computer you control that others can reach, such as a small VPS. We host nothing: workbooks go only to the relay you run, and only encrypted.</p>
      <pre className="cb-code">{`RELAY_ADMIN_TOKEN=<a long random value> \\
RELAY_HOST=0.0.0.0 RELAY_PORT=8443 \\
RELAY_TLS_CERT=cert.pem RELAY_TLS_KEY=key.pem \\
npm run relay`}</pre>
      <p className="cb-muted">TLS: give it a certificate for its domain (for example from Let's Encrypt), or keep it on 127.0.0.1 behind a reverse proxy that does TLS. Without TLS it refuses to listen beyond the computer it runs on. Other settings: <code>RELAY_DATA_DIR</code>, <code>RELAY_MAX_ROOMS</code>, <code>RELAY_MAX_ROOM_BYTES</code>, <code>RELAY_IDLE_DAYS</code>; <code>RELAY_OPEN_ROOMS=1</code> lets anyone who reaches it create rooms. Details: server/relay/README.md.</p>
    </details>
  )
}

/** Share…, Internet tab, before the workbook is shared. */
export function InternetShareForm({ controller, initialName }: { controller: CollabController; initialName: string }) {
  const [relays, setRelays] = useState<string[] | null>(null)
  const [address, setAddress] = useState('')
  const [name, setName] = useState(initialName)
  const [admin, setAdmin] = useState('')
  const [passphrase, setPassphrase] = useState('')
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  useEffect(() => {
    loadRelay().then((relay) => relay.relaySettings.list()).then((list) => {
      setRelays(list)
      setAddress((current) => current || list[0] || '')
    }, (err) => {
      setRelays([])
      setError(message(err))
    })
  }, [])
  const saved = !!relays?.length && relays[0] === address
  const saveAddress = () => {
    setError(null)
    loadRelay().then(async (relay) => {
      const normal = relay.normaliseRelayUrl(address)
      if (!normal) throw new Error('A relay address starts with wss:// or https:// (ws:// only for a relay on this computer).')
      const list = await relay.relaySettings.add(normal)
      setRelays(list)
      setAddress(list[0])
    }).catch((err) => setError(message(err)))
  }
  return (
    <div data-testid="relay-share">
      <p className="cb-muted">Shares this workbook through a relay server that you run yourself. Off until you enter its address. Everything is encrypted in this browser before it leaves: the relay stores and forwards only ciphertext.</p>
      {isDesktop && <p className="cb-muted" data-testid="relay-settings-hint">The saved address is also in {DESKTOP_SETTINGS} (⌘,) under Collaboration.</p>}
      <div className="cb-row">
        <label className="cb-field cb-grow">Relay server address
          <input value={address} placeholder="wss://relay.example.com" onChange={(e) => setAddress(e.target.value)} aria-label="Relay server address" spellCheck={false} list="cb-relays" />
        </label>
        <datalist id="cb-relays">{relays?.map((r) => <option key={r} value={r} />)}</datalist>
        <button type="button" onClick={saveAddress} disabled={!address.trim() || saved}>{saved ? 'Saved' : 'Save'}</button>
      </div>
      <HowToRun />
      {saved && (
        <>
          <label className="cb-field">Name <input value={name} onChange={(e) => setName(e.target.value)} aria-label="Internet workbook name" /></label>
          <label className="cb-field">Room-creation token (if your relay needs one; not stored) <input type="password" autoComplete="off" value={admin} onChange={(e) => setAdmin(e.target.value)} aria-label="Room-creation token" /></label>
          <label className="cb-field">Passphrase (optional: people also need it, so a leaked link alone opens nothing) <input type="password" autoComplete="new-password" value={passphrase} onChange={(e) => setPassphrase(e.target.value)} aria-label="Link passphrase" /></label>
        </>
      )}
      {error && <p className="cb-error" role="alert">{error}</p>}
      <div className="cb-actions">
        <button type="button" onClick={() => controller.openDialog(null)}>Cancel</button>
        <button type="button" className="cb-primary" disabled={!saved || busy || !name.trim()} onClick={() => {
          setBusy(true)
          setError(null)
          controller.shareInternet({ relay: address, admin: admin || undefined, name: name.trim(), passphrase: passphrase || undefined })
            .then(() => controller.openDialog('share'), (err) => setError(message(err)))
            .finally(() => setBusy(false))
        }}>{busy ? 'Encrypting and uploading…' : 'Share on the internet'}</button>
      </div>
    </div>
  )
}

/** Share…, once an internet workbook is open: state, people, links, Rotate link, Stop sharing. */
export function InternetManage({ controller, state }: { controller: CollabController; state: CollabState }) {
  const doc = state.doc
  const internet = doc?.internet
  const [links, setLinks] = useState<{ edit: string; view: string; passphrase: boolean } | null>(null)
  const [shown, setShown] = useState<'edit' | 'view'>('edit')
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const [passphrase, setPassphrase] = useState('')
  useEffect(() => {
    controller.internetLinks().then(setLinks, (err) => setError(message(err)))
  }, [controller, internet?.room])
  if (!doc || !internet) return null
  const status = state.status
  const connection = !status ? 'Not connected' : status.resyncing ? 'Reloading the shared version…' : status.connection === 'connected' ? (status.waiting ? 'Connected, saving…' : 'Connected') : status.connection === 'offline' ? 'Offline' : 'Reconnecting…'
  const others = state.peers.filter((p) => p.sessionId && p.user.id !== state.user?.id)
  const url = links ? links[shown] : ''
  return (
    <div data-testid="relay-manage">
      <div className="cb-network cb-network--on">
        <p><b>Internet:</b> relay <code>{hostOf(internet.relay)}</code> — <span data-testid="relay-connection">{connection}</span></p>
        <p data-testid="relay-encryption"><b>End-to-end encrypted; the relay cannot read this workbook.</b>{links?.passphrase ? ' The links also need the passphrase.' : ''}</p>
      </div>
      {internet.owner && links && (
        <>
          <div className="cb-tabs" role="tablist" aria-label="Link">
            {(['edit', 'view'] as const).map((role) => <button key={role} type="button" role="tab" aria-selected={shown === role} className={shown === role ? 'cb-tab cb-tab--on' : 'cb-tab'} onClick={() => setShown(role)}>{role === 'edit' ? 'Edit link' : 'View-only link'}</button>)}
          </div>
          <div className="cb-made">
            <input readOnly value={url} aria-label={shown === 'edit' ? 'Internet edit link' : 'Internet view-only link'} data-testid={shown === 'edit' ? 'relay-edit-link' : 'relay-view-link'} onFocus={(e) => e.currentTarget.select()} />
            <button type="button" onClick={() => void navigator.clipboard?.writeText(url).catch(() => {})}>Copy</button>
            <p className="cb-muted">The key is in the part after #, which browsers never send to a server. Anyone with this link{links.passphrase ? ' and the passphrase' : ''} can {shown === 'edit' ? 'edit' : 'view'}: send it privately.</p>
            <QrCode text={url} />
          </div>
          <h3>Replace or end the links</h3>
          <div className="cb-row">
            <label className="cb-field cb-grow">New passphrase for rotated links (optional) <input type="password" autoComplete="new-password" value={passphrase} onChange={(e) => setPassphrase(e.target.value)} aria-label="New link passphrase" /></label>
          </div>
          <div className="cb-row">
            <button type="button" disabled={busy} title="New key and new tokens; people connected now are moved, old links stop working" onClick={() => {
              if (!window.confirm('Make new links? The current links stop working; people connected now are moved to the new ones.')) return
              setBusy(true)
              setError(null)
              controller.rotateInternet(passphrase || undefined).then(() => controller.openDialog('share'), (err) => setError(message(err))).finally(() => setBusy(false))
            }}>Rotate link</button>
            <button type="button" disabled={busy} title="Deletes the room on the relay; everyone is disconnected" onClick={() => {
              if (!window.confirm('Stop sharing? The room and its encrypted copy are deleted from the relay and everyone is disconnected. The workbook stays open here.')) return
              setBusy(true)
              controller.stopInternet().then(() => controller.openDialog(null), (err) => setError(message(err))).finally(() => setBusy(false))
            }}>Stop sharing</button>
          </div>
        </>
      )}
      {!internet.owner && <p className="cb-muted">You have {doc.role} access. Only the owner hands out links, rotates them or stops sharing.</p>}
      <h3>Connected now</h3>
      <ul className="cb-list" data-testid="relay-people">
        {state.user && <li><span><Avatar name={state.user.name} color={state.user.color} small /> {state.user.name} (you) · {doc.role}</span></li>}
        {others.map((peer) => <li key={peer.sessionId}><span><Avatar name={peer.user.name} color={peer.user.color} small /> {peer.user.name} <span className="cb-muted">(not verified)</span> · {peer.role}</span></li>)}
      </ul>
      <p className="cb-muted">Names are what each person typed; the relay cannot vouch for them.</p>
      {error && <p className="cb-error" role="alert">{error}</p>}
      <div className="cb-actions"><button type="button" onClick={() => controller.openDialog(null)}>Done</button></div>
    </div>
  )
}

/** Opening an internet link: trust its relay (once, saved on this computer) and the passphrase if it has one. */
export function RelayJoinDialog({ controller, state }: { controller: CollabController; state: CollabState }) {
  const join = state.relayJoin
  const [passphrase, setPassphrase] = useState('')
  const [busy, setBusy] = useState(false)
  if (!join) return null
  const close = () => controller.openDialog(null)
  return (
    <Modal title="Open internet workbook" onClose={close}>
      <form onSubmit={(e) => {
        e.preventDefault()
        setBusy(true)
        const pass = passphrase
        setPassphrase('')
        controller.confirmRelayJoin(pass || undefined).finally(() => setBusy(false))
      }}>
        {!join.trusted && <p>This link uses the relay server <code>{hostOf(join.relay)}</code>, which this computer has not used before. Connect only if you trust whoever sent the link: the workbook is end-to-end encrypted, but the relay sees when you connect and from which address.</p>}
        {join.passphrase && <label className="cb-field">Passphrase <input type="password" autoFocus autoComplete="off" value={passphrase} onChange={(e) => setPassphrase(e.target.value)} aria-label="Passphrase" /></label>}
        {join.error && <p className="cb-error" role="alert">{join.error}</p>}
        <div className="cb-actions">
          <button type="button" onClick={close}>Cancel</button>
          <button type="submit" className="cb-primary" disabled={busy || (join.passphrase && !passphrase)}>{join.trusted ? 'Open' : 'Connect and open'}</button>
        </div>
      </form>
    </Modal>
  )
}
