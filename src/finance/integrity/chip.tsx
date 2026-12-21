/**
 * The "Check Model" status chip on the Finance tab: the icon of a ribbon button, drawn
 * as a small chip with the background check's error and warning counts. Univer draws
 * the button and its name; this component is registered as the button's icon, follows
 * the check's state and keeps the button's accessible name in step with the counts.
 * It draws the kit's shield (art-tabs-b.ts, `finance-icon-integrity-shield`) with the
 * counts as a badge over its corner.
 * The numbers are CSS generated content, so the button's text stays "Check Model" (the
 * a11y labeller and label-in-name checks compare against it).
 */
import { useEffect, useLayoutEffect, useReducer, useRef, useSyncExternalStore } from 'react'
import { hasIcon, icon, loadAllArt } from '../../icons'
import { type IntegrityStatus, statusText } from './status'
import './chip.css'

export const INTEGRITY_STATUS_COMMAND = 'finance.integrity-status'

const SHIELD = 'finance-icon-integrity-shield'

export function IntegrityChip({ status }: { status: IntegrityStatus }) {
  const state = useSyncExternalStore(status.subscribe, status.getSnapshot)
  const ref = useRef<HTMLSpanElement>(null)
  const counts = state.result?.counts ?? null
  const text = statusText(state)
  // The shield is in the lazily loaded tab art: draw it once that has arrived.
  const [, artLoaded] = useReducer((n: number) => n + 1, 0)
  useEffect(() => {
    if (!hasIcon(SHIELD)) void loadAllArt().then(artLoaded, () => undefined)
  }, [])
  const tone = !counts ? 'idle' : counts.error ? 'error' : counts.warning ? 'warning' : 'ok'
  useLayoutEffect(() => {
    const button = ref.current?.closest('[data-u-command]')
    const target = button?.matches('button') ? button : button?.querySelector('button')
    target?.setAttribute('aria-label', `Check Model: ${text}. Open Model Check`)
    target?.setAttribute('title', `Check Model: ${text}${state.result?.truncated ? ' (part of a large workbook)' : ''}. Click to open Model Check.`)
  }, [text, state.result?.truncated])
  return (
    <span ref={ref} className={`fin-chip fin-chip--${tone}${state.running ? ' fin-chip--running' : ''}${hasIcon(SHIELD) ? ' fin-chip--art' : ''}`} data-testid="integrity-chip" data-errors={counts?.error ?? ''} data-warnings={counts?.warning ?? ''} aria-hidden="true">
      {icon(SHIELD, 32, { className: 'fin-chip__art' })}
      <span className="fin-chip__badge">
      {counts ? (
        <>
          <span className="fin-chip__n fin-chip__n--error" data-n={counts.error} />
          <span className="fin-chip__n fin-chip__n--warning" data-n={counts.warning} />
        </>
      ) : (
        <span className="fin-chip__n" data-n={state.running ? '…' : '–'} />
      )}
      </span>
    </span>
  )
}
