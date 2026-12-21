import { useEffect, useRef, useState } from 'react'
import './io-ui.css'
import { useExitRef } from '../../app/motion'

/**
 * Asks for the password of an encrypted workbook. The password stays in this
 * component's state until it is handed to `onSubmit`, and is cleared when the
 * dialog closes; it is never stored, logged or sent anywhere.
 */
export function PasswordDialog({ fileName, error, busy, onSubmit, onCancel }: {
  fileName: string
  /** Decrypting: deriving the key takes a moment (100,000 rounds of hashing). */
  busy: boolean
  /** Shown after a wrong password, so the user can try again. */
  error: string | null
  onSubmit: (password: string) => void
  onCancel: () => void
}) {
  const [password, setPassword] = useState('')
  const input = useRef<HTMLInputElement>(null)
  useEffect(() => {
    input.current?.focus()
    // A wrong password is cleared so the next attempt starts empty.
    setPassword('')
  }, [error])
  // Pops in (app.css) and fades out when closed, without holding up the close (src/app/motion.ts).
  const exitRef = useExitRef()
  return (
    <div ref={exitRef} className="io-modal" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) onCancel() }}>
      <form
        className="io-modal__box"
        role="dialog"
        aria-modal="true"
        aria-labelledby="io-password-title"
        onSubmit={(event) => {
          event.preventDefault()
          const value = password
          setPassword('')
          onSubmit(value)
        }}
        onKeyDown={(event) => { if (event.key === 'Escape') onCancel() }}
      >
        <h2 id="io-password-title">Password required</h2>
        <p>“{fileName}” is protected with a password. Enter it to open the workbook.</p>
        <input
          ref={input}
          type="password"
          autoComplete="off"
          aria-label="Password"
          value={password}
          onChange={(event) => setPassword(event.target.value)}
        />
        {error && <p className="io-modal__error" role="alert">{error}</p>}
        {busy && <p className="io-modal__busy" role="status">Decrypting…</p>}
        <div className="io-modal__actions">
          <button type="button" onClick={onCancel}>Cancel</button>
          <button type="submit" disabled={!password || busy}>Open</button>
        </div>
      </form>
    </div>
  )
}
