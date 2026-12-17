import { useEffect, useRef, useState, type KeyboardEvent, type ReactNode, type Ref } from 'react'
import { AppLogo, BarIcon } from '../bar-icons'
import type { DesktopWelcomeBridge } from '../files'
import { useEscapeToClose } from '../use-escape'
import './welcome.css'

/**
 * The desktop app's first-run welcome sheet (docs/standalone-app-plan.md S3). The shell decides
 * when it shows (electron/main.cjs: the first window of a launch, without a file, on the first
 * launch of a profile or with "Show this at start" on); this is only the sheet.
 *
 * Keyboard first: the first choice has focus, ↑/↓ move between the choices, Tab stays inside
 * the sheet, Esc or Close dismisses it and gives focus back to where it was.
 */
export interface WelcomeActions {
  newWorkbook(): void
  open(): void
  newFromTemplate(): void
}

export default function WelcomeDialog({ bridge, showAtStart: initialShowAtStart, actions, onClose }: {
  bridge: DesktopWelcomeBridge
  showAtStart: boolean
  actions: WelcomeActions
  onClose: () => void
}) {
  const box = useRef<HTMLDivElement>(null)
  const first = useRef<HTMLButtonElement>(null)
  const [showAtStart, setShowAtStart] = useState(initialShowAtStart)
  const [defaultResult, setDefaultResult] = useState<{ ok: boolean; text: string } | null>(null)
  const [busy, setBusy] = useState(false)

  useEffect(() => {
    const before = document.activeElement
    first.current?.focus()
    return () => {
      if (before instanceof HTMLElement && before.isConnected) before.focus()
    }
  }, [])
  useEscapeToClose(onClose)

  const choose = (run: () => void) => () => {
    onClose()
    run()
  }

  const makeDefault = async () => {
    setBusy(true)
    setDefaultResult(null)
    try {
      const result = await bridge.makeDefault()
      setDefaultResult(result ? { ok: result.ok || !!result.cancelled, text: result.message } : { ok: false, text: 'That did not work.' })
    } catch {
      setDefaultResult({ ok: false, text: 'That did not work.' })
    } finally {
      setBusy(false)
    }
  }

  /** ↑/↓ between the four choices; Tab wraps inside the sheet. */
  const onKeyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    const root = box.current
    if (!root) return
    if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      const choices = [...root.querySelectorAll<HTMLButtonElement>('.wl-choice')]
      const at = choices.indexOf(document.activeElement as HTMLButtonElement)
      if (at < 0) return
      event.preventDefault()
      choices[(at + (event.key === 'ArrowDown' ? 1 : choices.length - 1)) % choices.length].focus()
    } else if (event.key === 'Tab') {
      const focusable = [...root.querySelectorAll<HTMLElement>('button:not([disabled]), input:not([disabled])')]
      if (!focusable.length) return
      const last = focusable[focusable.length - 1]
      if (event.shiftKey && document.activeElement === focusable[0]) {
        event.preventDefault()
        last.focus()
      } else if (!event.shiftKey && document.activeElement === last) {
        event.preventDefault()
        focusable[0].focus()
      }
    }
  }

  const choice = (label: string, hint: string, icon: ReactNode, run: () => void, ref?: Ref<HTMLButtonElement>) => (
    <li>
      <button ref={ref} type="button" className="wl-choice" onClick={run}>
        <span className="wl-choice__icon" aria-hidden="true">{icon}</span>
        <span className="wl-choice__text">
          <span className="wl-choice__label">{label}</span>
          <span className="wl-choice__hint">{hint}</span>
        </span>
      </button>
    </li>
  )

  return (
    <div className="wl-modal" role="presentation">
      <div ref={box} className="wl-box" role="dialog" aria-modal="true" aria-labelledby="wl-title" aria-describedby="wl-intro" data-testid="welcome" onKeyDown={onKeyDown}>
        <div className="wl-head">
          <span className="wl-logo"><AppLogo size={44} grid /></span>
          <div>
            <h2 id="wl-title">Welcome to Spreads</h2>
            <p id="wl-intro" className="wl-muted">Start a workbook, or set up the extras first. Everything here is also in the menu bar.</p>
          </div>
        </div>
        <ul className="wl-choices" aria-label="Get started">
          {choice('New workbook', 'An empty workbook in this window', <BarIcon.New />, choose(actions.newWorkbook), first)}
          {choice('Open…', 'A Spreads, Excel, CSV or other file (⌘O)', <BarIcon.Open />, choose(actions.open))}
          {choice('New from Template…', 'Budgets, invoices, trackers and other ready-made workbooks', <BarIcon.Template />, choose(actions.newFromTemplate))}
          {choice('Set up AI & market data', 'Spreads › Settings… (⌘,): Claude, a market data provider and more', <BarIcon.Settings />, () => bridge.openSettings())}
        </ul>
        <div className="wl-default">
          <button type="button" className="wl-link" disabled={busy} onClick={() => void makeDefault()}>Make Spreads the default app for .sheet files</button>
          <p className="wl-muted wl-small">Only Spreads workbooks (.sheet). Excel and CSV files keep their app; Spreads is under Open With for them.</p>
          <p className={`wl-small${defaultResult && !defaultResult.ok ? ' wl-error' : ''}`} role="status" aria-live="polite">{busy ? 'Waiting for your answer…' : defaultResult?.text ?? ''}</p>
        </div>
        <div className="wl-foot">
          <label className="wl-check">
            <input
              type="checkbox"
              checked={showAtStart}
              onChange={(event) => {
                const show = event.target.checked
                setShowAtStart(show)
                void bridge.setShowAtStart(show)
              }}
            />
            Show this at start
          </label>
          <button type="button" className="wl-close" onClick={onClose}>Close</button>
        </div>
      </div>
    </div>
  )
}
