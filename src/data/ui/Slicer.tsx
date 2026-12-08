/**
 * A slicer: a floating panel that filters one field on one or more pivots. Univer
 * mounts it for a floating drawing and passes the drawing's `data` (the slicer
 * spec); every click writes the spec back through `updateSlicer`, which is one undo
 * step, and the bound pivots redraw. A date field can use the timeline variant:
 * a strip of months, quarters or years from which a span is picked.
 */
import { type MouseEvent, useEffect, useMemo, useRef, useState } from 'react'
import { useController } from '../current'
import type { CellScalar } from '../model'
import type { SlicerItem } from '../pivots'
import { migrateSlicer, type TimelineUnit } from '../pivot/slicers'

export interface SlicerFrameProps {
  data?: { slicer?: unknown }
  unitId?: string
  floatDomId?: string
}

const stop = (event: { stopPropagation(): void }) => event.stopPropagation()
/** Univer forwards pointer and wheel events on a floating object to the grid; a slicer's controls keep theirs. */
const KEEP_FROM_GRID = { onPointerDown: stop, onPointerUp: stop, onPointerMove: stop, onWheel: stop, onDoubleClick: stop }

export function SlicerFrame({ data, floatDomId }: SlicerFrameProps) {
  const controller = useController()
  const raw = data?.slicer
  const spec = useMemo(() => {
    const migrated = migrateSlicer(raw)
    return migrated && floatDomId ? { ...migrated, id: floatDomId } : migrated
  }, [raw, floatDomId])
  const [items, setItems] = useState<SlicerItem[] | null>(null)
  const [complete, setComplete] = useState(true)
  const [problem, setProblem] = useState<string | null>(null)
  const [settings, setSettings] = useState(false)
  const anchor = useRef<string | null>(null)

  const id = spec?.id ?? ''
  const pivots = controller?.pivots
  const bound = spec?.pivotIds.join(',') ?? ''
  // The items depend on the source's data, so they are read again when a bound pivot was redrawn.
  const dataVersion = spec?.pivotIds.map((pivotId) => JSON.stringify(pivots?.get(pivotId)?.footprint ?? null)).join('|') ?? ''
  useEffect(() => {
    if (!pivots || !id) return
    let live = true
    pivots.slicerItems(id).then((result) => {
      if (!live) return
      setItems(result.items)
      setComplete(result.complete)
      setProblem(result.problem ?? null)
    }, () => {})
    return () => {
      live = false
    }
  }, [pivots, id, bound, spec?.column, spec?.unit, spec?.kind, JSON.stringify(spec?.group), dataVersion])

  if (!controller || !pivots || !spec) return <div className="sd-slicer" />

  const update = (change: Parameters<typeof pivots.updateSlicer>[1]) => pivots.updateSlicer(id, change)
  const title = spec.title || spec.column
  const candidates = pivots.list().filter((pivot) => pivots.fields(pivot).some((field) => field.name === spec.column))

  const header = (
    <div className="sd-slicer__head">
      <strong title={title}>{title}</strong>
      <button
        type="button"
        className="sd-icon"
        title="Clear filter"
        aria-label="Clear filter"
        disabled={spec.kind === 'timeline' ? !spec.from && !spec.to : spec.selected === null}
        onClick={() => update(spec.kind === 'timeline' ? { from: null, to: null } : { selected: null })}
      >
        ⌫
      </button>
      <button type="button" className="sd-icon" title="Connections" aria-label="Slicer settings" aria-expanded={settings} onClick={() => setSettings((open) => !open)}>⋯</button>
    </div>
  )

  const settingsPanel = settings && (
    <div className="sd-slicer__settings">
      <span className="sd-note">Filters these pivot tables:</span>
      {candidates.map((pivot) => (
        <label key={pivot.id} className="sd-check">
          <input
            type="checkbox"
            checked={spec.pivotIds.includes(pivot.id)}
            onChange={(event) => update({ pivotIds: event.target.checked ? [...spec.pivotIds, pivot.id] : spec.pivotIds.filter((other) => other !== pivot.id) })}
          />
          {pivot.name}
        </label>
      ))}
      {candidates.length === 0 && <span className="sd-note">No pivot table has this field.</span>}
      <button type="button" className="sd-link" onClick={() => pivots.removeSlicer(id)}>Remove slicer</button>
    </div>
  )

  if (spec.kind === 'timeline') {
    const unit: TimelineUnit = spec.unit ?? 'month'
    const keys = (items ?? []).map((item) => String(item.key))
    const from = spec.from ? keys.indexOf(spec.from) : -1
    const to = spec.to ? keys.indexOf(spec.to) : -1
    const inSpan = (i: number) => (from >= 0 || to >= 0) && i >= (from < 0 ? 0 : from) && i <= (to < 0 ? keys.length - 1 : to)
    const pick = (key: string, event: MouseEvent) => {
      // Shift-click extends the span from the last plain click; a plain click starts a new one.
      if (event.shiftKey && anchor.current && keys.includes(anchor.current)) {
        const a = keys.indexOf(anchor.current)
        const b = keys.indexOf(key)
        update({ from: keys[Math.min(a, b)], to: keys[Math.max(a, b)] })
        return
      }
      anchor.current = key
      update(spec.from === key && spec.to === key ? { from: null, to: null } : { from: key, to: key })
    }
    return (
      <div className="sd-slicer sd-slicer--timeline" data-slicer={id} {...KEEP_FROM_GRID}>
        {header}
        {settingsPanel}
        <div className="sd-slicer__bar">
          <select className="sd-input" aria-label="Timeline unit" value={unit} onChange={(event) => update({ unit: event.target.value as TimelineUnit, from: null, to: null })}>
            <option value="month">Months</option>
            <option value="quarter">Quarters</option>
            <option value="year">Years</option>
          </select>
          <span className="sd-note">{spec.from ? (spec.from === spec.to ? spec.from : `${spec.from} to ${spec.to ?? '…'}`) : 'All periods'} · shift-click for a span</span>
        </div>
        {problem && <p className="sd-note sd-note--error">{problem}</p>}
        <div className="sd-timeline">
          {keys.map((key, i) => (
            <button key={key} type="button" className={`sd-timeline__period${inSpan(i) ? ' is-on' : ''}`} aria-pressed={inSpan(i)} onClick={(event) => pick(key, event)}>{key}</button>
          ))}
          {items && keys.length === 0 && !problem && <span className="sd-note">No dates.</span>}
        </div>
      </div>
    )
  }

  const selected = spec.selected === null ? null : new Set<CellScalar>(spec.selected)
  const toggle = (key: CellScalar, event: MouseEvent) => {
    const all = (items ?? []).map((item) => item.key)
    // A plain click picks just this item; Ctrl/Cmd-click adds to or removes from the selection.
    if (!(event.metaKey || event.ctrlKey)) {
      update({ selected: selected && selected.size === 1 && selected.has(key) ? null : [key] })
      return
    }
    const next = new Set(selected ?? all)
    if (next.has(key)) next.delete(key)
    else next.add(key)
    update({ selected: next.size === all.length ? null : all.filter((entry) => next.has(entry)) })
  }
  return (
    <div className="sd-slicer" data-slicer={id} {...KEEP_FROM_GRID}>
      {header}
      {settingsPanel}
      {problem && <p className="sd-note sd-note--error">{problem}</p>}
      <ul className="sd-slicer__items">
        {(items ?? []).map((item) => {
          const on = selected ? selected.has(item.key) : true
          return (
            <li key={String(item.key)}>
              <button type="button" className={`sd-slicer__item${on ? ' is-on' : ''}`} aria-pressed={on} title="Click to pick, Ctrl/Cmd-click to add" onClick={(event) => toggle(item.key, event)}>
                {item.label}
              </button>
            </li>
          )
        })}
        {!items && <li className="sd-note">Loading…</li>}
        {!complete && <li className="sd-note">Only the first 1,000 items are listed.</li>}
      </ul>
    </div>
  )
}
