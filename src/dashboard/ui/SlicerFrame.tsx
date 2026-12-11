/**
 * A slicer or timeline: the floating panel Univer mounts for a slicer drawing.
 * It serves every kind of slicer: bound to pivots (items from the data feature),
 * to a Univer table or range, or to a data table, and filters whatever it is
 * connected to (src/dashboard/slicers.ts).
 *
 * Click picks one item (again: all); Ctrl/Cmd-click, or the multi-select toggle,
 * adds and removes items; the clear button selects everything. Items with no rows
 * left by the other slicers on the same data are greyed (or hidden, per the
 * slicer's settings). Long lists get a search box.
 */
import { type CSSProperties, type MouseEvent, useEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import { getController as peekDataController } from '../../data/current'
import { migrateSlicer, type TimelineUnit } from '../../data/pivot/slicers'
import { useDashboard } from '../current'
import { clickItem, clickPeriod, keyId, searchItems } from '../keys'
import type { SlicerItemView } from '../slicers'

export interface SlicerFrameProps {
  data?: { slicer?: unknown }
  unitId?: string
  floatDomId?: string
}

const stop = (event: { stopPropagation(): void }) => event.stopPropagation()
/** Univer forwards pointer and wheel events on a floating object to the grid; the slicer's controls keep theirs. */
const KEEP_FROM_GRID = { onPointerDown: stop, onPointerUp: stop, onPointerMove: stop, onWheel: stop, onDoubleClick: stop, onKeyDown: stop }

const noop = () => () => {}

/** Re-renders when the data feature reports a change (pivots redrawn, tables loaded). */
function useDataVersion(): number {
  const data = peekDataController()
  return useSyncExternalStore(data?.subscribe ?? noop, data?.getVersion ?? (() => 0))
}

export default function SlicerFrame({ data, floatDomId, unitId }: SlicerFrameProps) {
  const dashboard = useDashboard()
  const dataVersion = useDataVersion()
  const runtime = dashboard?.runtime
  const id = floatDomId ?? ''
  const ref = runtime?.slicer(id, unitId) ?? null
  const stored = useMemo(() => migrateSlicer(data?.slicer), [data?.slicer])
  const spec = ref?.spec ?? (stored ? { ...stored, id } : null)
  const [items, setItems] = useState<SlicerItemView[] | null>(null)
  const [complete, setComplete] = useState(true)
  const [problem, setProblem] = useState<string | null>(null)
  const [menu, setMenu] = useState(false)
  const [multi, setMulti] = useState(false)
  const [search, setSearch] = useState('')
  const anchor = useRef<string | null>(null)
  const version = runtime?.getVersion() ?? 0

  useEffect(() => {
    if (!runtime || !id) return
    let live = true
    runtime.items(id, unitId).then((result) => {
      if (!live) return
      setItems(result.items)
      setComplete(result.complete)
      setProblem(result.problem ?? null)
    }, () => {})
    return () => {
      live = false
    }
  }, [runtime, id, unitId, version, dataVersion])

  if (!dashboard || !runtime || !spec) return <div className="dsl" />
  const look = spec.look ?? {}
  const title = spec.title || spec.column
  const viewer = dashboard.isViewer(unitId ?? dashboard.activeUnitId() ?? '')
  const local = runtime.isLocal(id, unitId)
  const filtering = spec.kind === 'timeline' ? !!(spec.from || spec.to) : spec.selected !== null
  const clear = () => runtime.setSelection(id, spec.kind === 'timeline' ? { from: null, to: null } : { selected: null }, unitId)
  const style = { '--dsl-item-h': `${look.itemHeight ?? 26}px`, '--dsl-columns': String(look.columns ?? 1) } as CSSProperties
  const className = `dsl dsl--${look.style ?? 'blue'}${spec.kind === 'timeline' ? ' dsl--timeline' : ''}`

  const header = look.showHeader === false ? null : (
    <div className="dsl__head">
      <strong title={title}>{title}</strong>
      {spec.kind === 'list' && (
        <button type="button" className={`dsl__icon${multi ? ' is-on' : ''}`} title="Multi-select (or hold Ctrl/Cmd)" aria-label="Multi-select" aria-pressed={multi} onClick={() => setMulti((on) => !on)}>☰</button>
      )}
      <button type="button" className="dsl__icon" title="Clear filter" aria-label="Clear filter" disabled={!filtering} onClick={clear}>⌫</button>
      <button type="button" className="dsl__icon" title="Slicer options" aria-label="Slicer options" aria-expanded={menu} onClick={() => setMenu((open) => !open)}>⋯</button>
    </div>
  )
  const options = menu && (
    <div className="dsl__menu" role="menu">
      <button type="button" role="menuitem" disabled={viewer} onClick={() => { setMenu(false); dashboard.open({ kind: 'connections', slicerId: id }) }}>Report Connections…</button>
      <button type="button" role="menuitem" disabled={viewer} onClick={() => { setMenu(false); dashboard.open({ kind: 'slicerSettings', slicerId: id }) }}>Slicer Settings…</button>
      {local && <button type="button" role="menuitem" onClick={() => { setMenu(false); runtime.resetOverlay(unitId) }}>Show the shared selection</button>}
      <button type="button" role="menuitem" disabled={viewer} onClick={() => { setMenu(false); runtime.remove(id, unitId) }}>Remove</button>
    </div>
  )
  const footer = (problem || local || !complete) && (
    <div className="dsl__foot">
      {problem && <span className="dsl__problem">{problem}</span>}
      {local && !problem && <span title="Viewers' slicer choices are kept in this tab only">Only in this tab</span>}
      {!complete && <span>Only the first items are listed.</span>}
    </div>
  )

  if (spec.kind === 'timeline') {
    const unit: TimelineUnit = spec.unit ?? 'month'
    const periods = (items ?? []).map((item) => String(item.key))
    const from = spec.from ? periods.indexOf(spec.from) : -1
    const to = spec.to ? periods.indexOf(spec.to) : -1
    const inSpan = (i: number) => (from >= 0 || to >= 0) && i >= (from < 0 ? 0 : from) && i <= (to < 0 ? periods.length - 1 : to)
    const pick = (key: string, event: MouseEvent) => {
      const next = clickPeriod(spec, periods, key, anchor.current, event.shiftKey)
      if (!event.shiftKey) anchor.current = key
      runtime.setSelection(id, next, unitId)
    }
    return (
      <div className={className} style={style} data-slicer={id} {...KEEP_FROM_GRID}>
        {header}
        {options}
        <div className="dsl__bar">
          <select aria-label="Timeline unit" value={unit} onChange={(event) => runtime.setSelection(id, { unit: event.target.value as TimelineUnit, from: null, to: null }, unitId)}>
            <option value="month">Months</option>
            <option value="quarter">Quarters</option>
            <option value="year">Years</option>
          </select>
          <span className="dsl__note">{spec.from ? (spec.from === spec.to ? spec.from : `${spec.from} – ${spec.to ?? '…'}`) : 'All periods'} · Shift-click for a span</span>
        </div>
        <div className="dsl__timeline" role="listbox" aria-label={title} aria-multiselectable>
          {(items ?? []).map((item, i) => (
            <button
              key={String(item.key)}
              type="button"
              role="option"
              aria-selected={inSpan(i)}
              className={`dsl__period${inSpan(i) ? ' is-on' : ''}${item.hasData ? '' : ' is-empty'}`}
              onClick={(event) => pick(String(item.key), event)}
            >
              {item.label}
            </button>
          ))}
          {items && !items.length && !problem && <span className="dsl__note">No dates.</span>}
        </div>
        {footer}
      </div>
    )
  }

  const all = (items ?? []).map((item) => item.key)
  const selected = spec.selected === null ? null : new Set(spec.selected.map(keyId))
  let shown = searchItems(items ?? [], search)
  if (look.hideEmpty) shown = shown.filter((item) => item.hasData || selected?.has(keyId(item.key)))
  else shown = [...shown.filter((item) => item.hasData), ...shown.filter((item) => !item.hasData)]
  const toggle = (key: SlicerItemView['key'], event: MouseEvent) => {
    runtime.setSelection(id, { selected: clickItem(spec.selected, all, key, multi || event.metaKey || event.ctrlKey) }, unitId)
  }
  return (
    <div className={className} style={style} data-slicer={id} {...KEEP_FROM_GRID}>
      {header}
      {options}
      {(items?.length ?? 0) > 8 && (
        <input className="dsl__search" type="search" placeholder="Search" aria-label={`Search ${title}`} value={search} onChange={(event) => setSearch(event.target.value)} />
      )}
      <ul className="dsl__items" role="listbox" aria-label={title} aria-multiselectable>
        {shown.map((item) => {
          const on = selected ? selected.has(keyId(item.key)) : true
          return (
            <li key={keyId(item.key)}>
              <button
                type="button"
                role="option"
                aria-selected={on}
                className={`dsl__item${on ? ' is-on' : ''}${item.hasData ? '' : ' is-empty'}`}
                title={`${item.label}${item.count ? ` (${item.count})` : ''}`}
                onClick={(event) => toggle(item.key, event)}
              >
                {item.label}
              </button>
            </li>
          )
        })}
        {!items && <li className="dsl__note">Loading…</li>}
        {items && !shown.length && !problem && <li className="dsl__note">{search ? 'No match.' : 'No items.'}</li>}
      </ul>
      {footer}
    </div>
  )
}
