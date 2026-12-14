/**
 * The bottom sheet that stands in for the ribbon on a phone: a handle, a row of group
 * tabs (Edit, Data, Insert, View) and the group's buttons. It rests at peek (one row,
 * under the grid), half or full (over the grid) — see ../sheet-state.ts for the rules.
 *
 * Keyboard: the handle is a button (Enter/Space: half or back to peek; Arrow Up/Down: step;
 * Esc anywhere in the sheet: back to peek, focus on the handle). Screen readers get a named
 * region with a tab list; the handle says whether the sheet is expanded.
 */
import { type CSSProperties, type PointerEvent as ReactPointerEvent, type ReactNode, useCallback, useEffect, useReducer, useRef, useState } from 'react'
import { currentHeight, INITIAL_SHEET, type SheetEvent, type SheetMetrics, sheetReducer, type SheetSnap } from '../sheet-state'

export interface SheetGroup {
  id: string
  label: string
  content: ReactNode
}

export interface BottomSheetProps {
  groups: SheetGroup[]
  /** Shown above the groups when the sheet is half or full open (e.g. sub-choices). */
  extra?: ReactNode
  /** The snap the parent wants (a button asked for more room), with a counter so the same request repeats. */
  request?: { snap: SheetSnap; n: number } | null
  onSnap?: (snap: SheetSnap) => void
}

const PEEK = 112

function useMetrics(): SheetMetrics {
  const measure = (): SheetMetrics => ({ viewport: window.visualViewport?.height ?? window.innerHeight, peek: PEEK, topReserve: 56 })
  const [metrics, setMetrics] = useState(measure)
  useEffect(() => {
    const update = () => setMetrics(measure())
    window.addEventListener('resize', update)
    window.visualViewport?.addEventListener('resize', update)
    return () => {
      window.removeEventListener('resize', update)
      window.visualViewport?.removeEventListener('resize', update)
    }
  }, [])
  return metrics
}

export function BottomSheet({ groups, extra, request, onSnap }: BottomSheetProps) {
  const metrics = useMetrics()
  const metricsRef = useRef(metrics)
  metricsRef.current = metrics
  const [state, dispatch] = useReducer((current: typeof INITIAL_SHEET, event: SheetEvent) => sheetReducer(current, event, metricsRef.current), INITIAL_SHEET)
  const [group, setGroup] = useState(groups[0]?.id ?? '')
  const handle = useRef<HTMLButtonElement>(null)
  const drag = useRef<{ id: number; y: number; t: number; v: number } | null>(null)

  useEffect(() => {
    if (request) dispatch({ type: 'set', snap: request.snap })
  }, [request])
  useEffect(() => onSnap?.(state.snap), [state.snap, onSnap])
  useEffect(() => {
    if (!groups.some((g) => g.id === group) && groups[0]) setGroup(groups[0].id)
  }, [groups, group])

  const height = currentHeight(state, metrics)
  const open = state.snap !== 'peek' || state.dragHeight !== null
  const active = groups.find((g) => g.id === group) ?? groups[0]

  const onPointerDown = useCallback((event: ReactPointerEvent) => {
    if (event.button !== 0) return
    drag.current = { id: event.pointerId, y: event.clientY, t: event.timeStamp, v: 0 }
    ;(event.currentTarget as HTMLElement).setPointerCapture?.(event.pointerId)
    dispatch({ type: 'dragStart', y: event.clientY })
  }, [])
  const onPointerMove = useCallback((event: ReactPointerEvent) => {
    const current = drag.current
    if (!current || current.id !== event.pointerId) return
    const dt = Math.max(1, event.timeStamp - current.t)
    current.v = (current.y - event.clientY) / dt
    current.y = event.clientY
    current.t = event.timeStamp
    dispatch({ type: 'dragMove', y: event.clientY })
  }, [])
  const onPointerUp = useCallback((event: ReactPointerEvent) => {
    const current = drag.current
    if (!current || current.id !== event.pointerId) return
    drag.current = null
    if (event.type === 'pointercancel') dispatch({ type: 'dragCancel' })
    else dispatch({ type: 'dragEnd', y: event.clientY, velocity: event.timeStamp - current.t < 100 ? current.v : 0 })
  }, [])

  const tabs = (
    <div className="ph-sheet__tabs" role="tablist" aria-label="Tool groups">
      {groups.map((g) => (
        <button
          key={g.id}
          type="button"
          role="tab"
          id={`ph-tab-${g.id}`}
          aria-selected={g.id === active?.id}
          aria-controls="ph-sheet-panel"
          tabIndex={g.id === active?.id ? 0 : -1}
          className={`ph-sheet__tab${g.id === active?.id ? ' is-on' : ''}`}
          onClick={() => setGroup(g.id)}
          onKeyDown={(event) => {
            if (event.key !== 'ArrowRight' && event.key !== 'ArrowLeft') return
            event.preventDefault()
            const i = groups.findIndex((x) => x.id === g.id)
            const next = groups[(i + (event.key === 'ArrowRight' ? 1 : groups.length - 1)) % groups.length]
            setGroup(next.id)
            document.getElementById(`ph-tab-${next.id}`)?.focus()
          }}
        >
          {g.label}
        </button>
      ))}
    </div>
  )

  return (
    <div className="ph-sheet-room">
      <section
        className={`ph-sheet ph-sheet--${state.snap}${state.dragHeight !== null ? ' is-dragging' : ''}`}
        aria-label="Tools"
        style={{ '--ph-sheet-h': `${height}px` } as CSSProperties}
        data-snap={state.snap}
        onKeyDown={(event) => {
          if (event.key === 'Escape' && open && !event.defaultPrevented) {
            event.preventDefault()
            dispatch({ type: 'escape' })
            handle.current?.focus()
          }
        }}
      >
        <div className="ph-sheet__grip" onPointerDown={onPointerDown} onPointerMove={onPointerMove} onPointerUp={onPointerUp} onPointerCancel={onPointerUp}>
          <button
            ref={handle}
            type="button"
            className="ph-sheet__handle"
            aria-label={open ? 'Show fewer tools' : 'Show more tools'}
            aria-expanded={open}
            aria-controls="ph-sheet-panel"
            onClick={(event) => {
              // Pointer taps are handled by the drag logic (a press that did not move); this is the keyboard.
              if (event.detail === 0) dispatch({ type: 'toggle' })
            }}
            onKeyDown={(event) => {
              if (event.key === 'ArrowUp') {
                event.preventDefault()
                dispatch({ type: 'up' })
              } else if (event.key === 'ArrowDown') {
                event.preventDefault()
                dispatch({ type: 'down' })
              }
            }}
          >
            <span className="ph-sheet__bar" aria-hidden="true" />
          </button>
        </div>
        {tabs}
        <div id="ph-sheet-panel" className="ph-sheet__panel" role="tabpanel" aria-labelledby={active ? `ph-tab-${active.id}` : undefined}>
          {active?.content}
          {open && extra}
        </div>
      </section>
    </div>
  )
}
