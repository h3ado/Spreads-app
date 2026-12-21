import { useEffect, useRef, useState } from 'react'
import { passwordStrength } from '../password-strength'
import './io-ui.css'
import { useExitRef } from '../../app/motion'

/**
 * Export › Excel workbook with password…: asks for the password twice and encrypts the
 * exported .xlsx with it (src/io/encrypt.ts). The password stays in this component's state
 * until it is handed to `onSubmit` and is cleared at once; it is never stored, logged,
 * put in a report or in the diagnostics context.
 */
export function EncryptDialog({ fileName, busy, error, onSubmit, onCancel }: {
  fileName: string
  /** Encrypting: deriving the key takes a moment (100,000 rounds of hashing). */
  busy: boolean
  error: string | null
  onSubmit: (password: string) => void
  onCancel: () => void
}) {
  const [password, setPassword] = useState('')
  const [confirm, setConfirm] = useState('')
  const [touched, setTouched] = useState(false)
  const first = useRef<HTMLInputElement>(null)
  useEffect(() => {
    first.current?.focus()
  }, [])
  // Nothing typed outlives the dialog.
  useEffect(() => () => {
    setPassword('')
    setConfirm('')
  }, [])
  const strength = passwordStrength(password)
  const mismatch = touched && confirm.length > 0 && confirm !== password
  const tooLong = password.length > 255
  const ready = !!password && password === confirm && !tooLong && !busy
  // Pops in (app.css) and fades out when closed, without holding up the close (src/app/motion.ts).
  const exitRef = useExitRef()
  return (
    <div ref={exitRef} className="io-modal" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget && !busy) onCancel() }}>
      <form
        className="io-modal__box io-encrypt"
        role="dialog"
        aria-modal="true"
        aria-labelledby="io-encrypt-title"
        aria-describedby="io-encrypt-note"
        onSubmit={(event) => {
          event.preventDefault()
          if (!ready) return
          const value = password
          setPassword('')
          setConfirm('')
          onSubmit(value)
        }}
        onKeyDown={(event) => { if (event.key === 'Escape' && !busy) onCancel() }}
      >
        <h2 id="io-encrypt-title">Encrypt with password</h2>
        <p id="io-encrypt-note">“{fileName}.xlsx” will be encrypted. Excel and this app ask for the password to open it. <strong>If you lose the password, the workbook cannot be recovered.</strong></p>
        <label className="io-encrypt__field">
          Password
          <input ref={first} type="password" autoComplete="new-password" value={password} disabled={busy} aria-describedby="io-encrypt-strength" onChange={(event) => setPassword(event.target.value)} />
        </label>
        <p id="io-encrypt-strength" className={`io-encrypt__strength io-encrypt__strength--${strength.score}`} aria-live="polite">{strength.label}</p>
        <label className="io-encrypt__field">
          Confirm password
          <input type="password" autoComplete="new-password" value={confirm} disabled={busy} aria-invalid={mismatch || undefined} onBlur={() => setTouched(true)} onChange={(event) => setConfirm(event.target.value)} />
        </label>
        {mismatch && <p className="io-modal__error" role="alert">The passwords do not match.</p>}
        {tooLong && <p className="io-modal__error" role="alert">Passwords can be at most 255 characters.</p>}
        {error && <p className="io-modal__error" role="alert">{error}</p>}
        {busy && <p className="io-modal__busy" role="status">Encrypting…</p>}
        <div className="io-modal__actions">
          <button type="button" onClick={onCancel} disabled={busy}>Cancel</button>
          <button type="submit" disabled={!ready}>Export</button>
        </div>
      </form>
    </div>
  )
}
