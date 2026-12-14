/**
 * The slicers of the active sheet as one touch-friendly list (Data › Slicers, or the
 * Dashboard group in dashboard mode): every item a 44 px toggle, each slicer with a Clear
 * button. On a phone the slicer frames on the sheet are small and often off screen; this
 * drives the same slicer runtime they do, so filters, charts and KPIs follow just the same.
 */
import { useEffect, useState } from 'react'
import type { DashboardController } from '../../dashboard/controller'
import { clickItem, clickPeriod, keyId } from '../../dashboard/keys'
import type { SlicerItemView, SlicerRef } from '../../dashboard/slicers'

export function SlicerPanel({ controller, sheetId }: { controller: DashboardController; sheetId: string }) {
  const runtime = controller.runtime
  const [, setVersion] = useState(0)
  useEffect(() => controller.subscribe(() => setVersion((v) => v + 1)), [controller])
  const refs = runtime.slicers().filter((ref) => ref.sheetId === sheetId)
  if (!refs.length) return <p className="ph-note">This sheet has no slicers.</p>
  return (
    <div className="ph-slicers">
      {refs.map((ref) => <SlicerBlock key={ref.id} controller={controller} slicer={ref} />)}
    </div>
  )
}

function SlicerBlock({ controller, slicer }: { controller: DashboardController; slicer: SlicerRef }) {
  const runtime = controller.runtime
  const spec = slicer.spec
  const [items, setItems] = useState<SlicerItemView[] | null>(null)
  const version = runtime.getVersion()
  useEffect(() => {
    let live = true
    runtime.items(slicer.id, slicer.unitId).then((result) => {
      if (live) setItems(result.items)
    }, () => {
      if (live) setItems([])
    })
    return () => {
      live = false
    }
  }, [runtime, slicer.id, slicer.unitId, version])

  const title = spec.title || spec.column
  const timeline = spec.kind === 'timeline'
  const filtering = timeline ? !!(spec.from || spec.to) : spec.selected !== null
  const headingId = `ph-slicer-${slicer.id}`
  const clear = () => runtime.setSelection(slicer.id, timeline ? { from: null, to: null } : { selected: null }, slicer.unitId)

  let body
  if (timeline) {
    const periods = (items ?? []).map((item) => String(item.key))
    const from = spec.from ? periods.indexOf(spec.from) : -1
    const to = spec.to ? periods.indexOf(spec.to) : -1
    const inSpan = (i: number) => (from >= 0 || to >= 0) && i >= (from < 0 ? 0 : from) && i <= (to < 0 ? periods.length - 1 : to)
    body = periods.map((key, i) => (
      <button key={key} type="button" className={`ph-slicer__item${inSpan(i) ? ' is-on' : ''}`} aria-pressed={inSpan(i)} onClick={() => runtime.setSelection(slicer.id, clickPeriod(spec, periods, key, null, false), slicer.unitId)}>
        {items?.[i]?.label ?? key}
      </button>
    ))
  } else {
    const all = (items ?? []).map((item) => item.key)
    const selected = spec.selected === null ? null : new Set(spec.selected.map(keyId))
    body = (items ?? []).map((item) => {
      const on = selected ? selected.has(keyId(item.key)) : false
      return (
        <button
          key={keyId(item.key)}
          type="button"
          className={`ph-slicer__item${on ? ' is-on' : ''}${item.hasData ? '' : ' is-empty'}`}
          aria-pressed={on}
          onClick={() => runtime.setSelection(slicer.id, { selected: clickItem(spec.selected, all, item.key, spec.selected !== null) }, slicer.unitId)}
        >
          {item.label}
          {item.count ? <span className="ph-slicer__count">{item.count}</span> : null}
        </button>
      )
    })
  }

  return (
    <section className="ph-slicer" aria-labelledby={headingId}>
      <div className="ph-slicer__head">
        <h3 id={headingId} className="ph-slicer__title">{title}</h3>
        <span className="ph-slicer__state">{filtering ? 'Filtered' : 'All'}</span>
        <button type="button" className="ph-button" disabled={!filtering} onClick={clear}>Clear</button>
      </div>
      <div className="ph-slicer__items" role="group" aria-label={title}>
        {items === null ? <span className="ph-note">Loading…</span> : body}
      </div>
    </section>
  )
}
