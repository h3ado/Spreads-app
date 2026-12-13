/**
 * One floating object on the grid. Univer mounts this for every object
 * drawing and passes the drawing's `data` (`{ object }`). Shapes are SVG;
 * controls are live widgets bound to their linked cells; linked pictures are
 * the print renderer's HTML of the source range, stretched to the box.
 *
 * Pointer events that reach the object's wrapper are forwarded by Univer to
 * the grid (that is how an object is selected and dragged). Controls stop
 * them on their working parts so a click ticks a box instead of starting a
 * drag; Ctrl/Cmd+click or a right-click selects a control, as in Excel.
 */
import { type CSSProperties, type PointerEvent as ReactPointerEvent, useEffect, useLayoutEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import { PAGE_CSS, renderPageHtml } from '../../print/html'
import type { ObjectRef } from '../controller'
import { getObjectsController } from '../current'
import { PX_PER_PT } from '../geometry'
import { type ControlSpec, LINE_KINDS, readObject, type ShapeSpec } from '../model'
import { cssFont, defaultMeasure, shapeSvg } from '../svg'
import './objects.css'

export interface ObjectFrameProps {
  data?: { object?: unknown }
  unitId?: string
  floatDomId?: string
}

const noop = () => () => {}
const FRAME_INSET = 4
const zero = () => 0
const stop = (event: { stopPropagation(): void }) => event.stopPropagation()
/** Handlers that keep presses on a control's working parts away from the grid. */
const OWN = { onPointerDown: stop, onPointerUp: stop, onPointerMove: stop, onMouseDown: stop, onWheel: stop }

export function ObjectFrame({ data, unitId, floatDomId }: ObjectFrameProps) {
  const controller = getObjectsController()
  useSyncExternalStore(controller?.subscribe ?? noop, controller?.getVersion ?? zero)
  const raw = data?.object
  const spec = useMemo(() => readObject(raw), [raw])
  const frameRef = useRef<HTMLDivElement>(null)
  const [visible, setVisible] = useState({ width: 0, height: 0 })
  const zoom = (unitId && controller?.api.getWorkbook(unitId)?.getActiveSheet()?.getZoom()) || 1
  const ref: ObjectRef | null = controller && floatDomId ? controller.find(floatDomId, unitId) : null
  // The object's own size (Univer shrinks the wrapper to the visible part when it is scrolled under the headers).
  const box = ref && controller ? controller.box(ref.id) : null
  // Univer draws the object 4 screen pixels smaller than its box (a 1px frame on each side, twice).
  const w = box ? Math.max(1, box.width - FRAME_INSET / zoom) : visible.width / zoom
  const h = box ? Math.max(1, box.height - FRAME_INSET / zoom) : visible.height / zoom

  useEffect(() => {
    const element = frameRef.current
    if (!element) return
    const measure = () => setVisible((current) => (current.width === element.clientWidth && current.height === element.clientHeight ? current : { width: element.clientWidth, height: element.clientHeight }))
    const observer = new ResizeObserver(measure)
    observer.observe(element)
    measure()
    return () => observer.disconnect()
  }, [])

  // Outlines, arrow heads and shadows reach past the box: let them show unless Univer is clipping the object at the headers.
  const whole = visible.width >= w * zoom - 1 && visible.height >= h * zoom - 1
  useLayoutEffect(() => {
    const inner = frameRef.current?.parentElement
    const outer = inner?.parentElement
    const value = spec?.type === 'shape' && whole ? 'visible' : ''
    if (inner) inner.style.overflow = value
    if (outer) outer.style.overflow = value
  }, [spec?.type, whole])

  const selected = !!ref && controller?.getSelectedId() === ref.id

  const onContextMenu = (event: React.MouseEvent) => {
    if (!controller || !ref) return
    event.preventDefault()
    event.stopPropagation()
    controller.openPanel(ref.id)
  }

  let body: React.ReactNode = null
  if (spec && ref && w > 0 && h > 0) {
    if (spec.type === 'shape') body = <ShapeView spec={spec} objectRef={ref} w={w} h={h} selected={selected} />
    else if (spec.type === 'control') body = <ControlView spec={spec} objectRef={ref} w={w} h={h} />
    else body = <PictureView objectRef={ref} w={w} h={h} />
  }
  return (
    <div
      ref={frameRef}
      className={`so-object${selected ? ' so-selected' : ''}`}
      data-object-id={floatDomId}
      onContextMenu={onContextMenu}
      onDoubleClick={() => {
        if (!controller || !ref) return
        if (ref.spec.type === 'shape' && ref.spec.text) controller.editText(ref.id)
        else controller.openPanel(ref.id)
      }}
    >
      {/* Anchored bottom-right like Univer's wrapper, so a partly hidden object is cut rather than squeezed. */}
      <div className="so-zoom" style={{ width: w, height: h, transform: zoom === 1 ? undefined : `scale(${zoom})` }}>{body}</div>
    </div>
  )
}

// ------------------------------------------------------------------ shapes

function ShapeView({ spec, objectRef, w, h, selected }: { spec: ShapeSpec; objectRef: ObjectRef; w: number; h: number; selected: boolean }) {
  const controller = getObjectsController()
  const [turn, setTurn] = useState(0)
  const editing = controller?.getEditingId() === objectRef.id
  const { svg, bleed } = useMemo(() => shapeSvg(editing && spec.text ? { ...spec, text: { ...spec.text, text: '' } } : spec, w, h, { measure: defaultMeasure() }), [spec, w, h, editing])

  // Excel's rotation handle: drag around the centre; Shift snaps to 15 degrees. Univer turns the box itself.
  const startRotate = (event: ReactPointerEvent<HTMLDivElement>) => {
    event.stopPropagation()
    event.preventDefault()
    if (!controller) return
    const frame = (event.currentTarget.closest('.so-object') as HTMLElement).getBoundingClientRect()
    const cx = frame.left + frame.width / 2
    const cy = frame.top + frame.height / 2
    const start = controller.rotation(objectRef.id)
    const startPointer = Math.atan2(event.clientY - cy, event.clientX - cx)
    let last = start
    const move = (e: PointerEvent) => {
      let a = start + ((Math.atan2(e.clientY - cy, e.clientX - cx) - startPointer) * 180) / Math.PI
      if (e.shiftKey) a = Math.round(a / 15) * 15
      last = Math.round(((a % 360) + 360) % 360)
      setTurn(last - start)
    }
    const up = () => {
      window.removeEventListener('pointermove', move, true)
      window.removeEventListener('pointerup', up, true)
      setTurn(0)
      controller.rotate(objectRef.id, last)
    }
    window.addEventListener('pointermove', move, true)
    window.addEventListener('pointerup', up, true)
  }

  return (
    <div className="so-turn" style={turn ? { transform: `rotate(${turn}deg)` } : undefined}>
      <div className="so-shape" style={{ left: -bleed, top: -bleed, width: w + bleed * 2, height: h + bleed * 2 }} dangerouslySetInnerHTML={{ __html: svg }} />
      {editing && spec.text && <TextEditor spec={spec} objectRef={objectRef} />}
      {selected && !editing && !LINE_KINDS.has(spec.kind) && (
        <div className="so-rotate" title="Drag to rotate (Shift snaps to 15°)" onPointerDown={startRotate} onPointerUp={stop} onMouseDown={stop} />
      )}
    </div>
  )
}

function TextEditor({ spec, objectRef }: { spec: ShapeSpec; objectRef: ObjectRef }) {
  const controller = getObjectsController()
  const text = spec.text!
  const [value, setValue] = useState(text.text)
  const area = useRef<HTMLTextAreaElement>(null)
  const opened = useRef(Date.now())
  useEffect(() => {
    // The grid takes focus back after the double-click that started editing; focus once it has.
    const focus = () => {
      if (document.activeElement === area.current) return
      area.current?.focus()
      area.current?.select()
    }
    focus()
    const timers = [setTimeout(focus, 30), setTimeout(focus, 150)]
    return () => timers.forEach(clearTimeout)
  }, [])
  const commit = () => {
    controller?.editText(null)
    if (value !== text.text) controller?.setText(objectRef.id, value)
  }
  const style: CSSProperties = {
    font: cssFont(text),
    color: text.color,
    textAlign: text.align,
    textDecoration: text.underline ? 'underline' : undefined,
  }
  return (
    <textarea
      ref={area}
      className="so-text-editor"
      style={style}
      value={value}
      onChange={(e) => setValue(e.target.value)}
      onBlur={() => {
        // Ignore the focus the grid takes right after the double-click.
        if (Date.now() - opened.current > 250) commit()
      }}
      onKeyDown={(e) => {
        e.stopPropagation()
        if (e.key === 'Escape') {
          setValue(text.text)
          controller?.editText(null)
        }
        if (e.key === 'Enter' && (e.metaKey || e.ctrlKey)) commit()
      }}
      {...OWN}
    />
  )
}

// ------------------------------------------------------------------ controls

function ControlView({ spec, objectRef, w, h }: { spec: ControlSpec; objectRef: ObjectRef; w: number; h: number }) {
  const controller = getObjectsController()
  if (!controller) return null
  const state = controller.getControlState(objectRef)
  const id = objectRef.id
  /** Plain clicks work the control; Ctrl/Cmd+click goes to the grid, which selects the control. */
  const press = (action: () => void) => ({
    onPointerDown: (e: ReactPointerEvent) => {
      if (e.ctrlKey || e.metaKey || e.button !== 0) return
      e.stopPropagation()
    },
    onPointerUp: (e: ReactPointerEvent) => {
      if (e.ctrlKey || e.metaKey || e.button !== 0) return
      e.stopPropagation()
    },
    onMouseDown: (e: React.MouseEvent) => {
      if (!e.ctrlKey && !e.metaKey) e.stopPropagation()
    },
    onClick: (e: React.MouseEvent) => {
      if (e.ctrlKey || e.metaKey) return
      e.stopPropagation()
      action()
    },
  })
  const label = <span className="so-label">{spec.label}</span>
  switch (spec.kind) {
    case 'button':
      return <button type="button" className="so-button" {...press(() => controller.runButton(id))}>{spec.label}</button>
    case 'checkbox':
      return (
        <div className="so-check" {...press(() => controller.toggleCheckbox(id))}>
          <span className={`so-box so-${state.checked}`} />
          {label}
        </div>
      )
    case 'option':
      return (
        <div className="so-check" {...press(() => controller.chooseOption(id))}>
          <span className={`so-radio so-${state.checked}`} />
          {label}
        </div>
      )
    case 'groupbox':
      return <fieldset className="so-group"><legend>{spec.label}</legend></fieldset>
    case 'label':
      return <div className="so-text-label">{spec.label}</div>
    case 'dropdown':
      return (
        <select className="so-select" value={state.value} {...OWN} onChange={(e) => controller.setValue(id, Number(e.target.value))}>
          <option value={0} hidden />
          {state.items.map((item, i) => <option key={i} value={i + 1}>{item}</option>)}
        </select>
      )
    case 'listbox':
      return (
        <div className="so-list" {...OWN}>
          {state.items.map((item, i) => (
            <div key={i} className={`so-item${state.value === i + 1 ? ' so-chosen' : ''}`} onClick={() => controller.setValue(id, i + 1)}>{item || ' '}</div>
          ))}
        </div>
      )
    case 'spinner':
      return (
        <div className="so-spin" {...OWN}>
          <button type="button" aria-label="Up" onClick={() => controller.step(id, 1)}>▲</button>
          <button type="button" aria-label="Down" onClick={() => controller.step(id, -1)}>▼</button>
        </div>
      )
    case 'scrollbar': {
      const horizontal = spec.horizontal ?? w > h
      const min = Math.min(spec.min ?? 0, spec.max ?? 100)
      const max = Math.max(spec.min ?? 0, spec.max ?? 100)
      return (
        <div className={`so-scroll ${horizontal ? 'so-h' : 'so-v'}`} {...OWN}>
          <button type="button" aria-label="Decrease" onClick={() => controller.step(id, -1)}>{horizontal ? '◀' : '▲'}</button>
          <input
            type="range"
            aria-label={spec.name}
            min={min}
            max={max}
            step={spec.step ?? 1}
            value={state.value}
            onChange={(e) => controller.setValue(id, Number(e.target.value))}
          />
          <button type="button" aria-label="Increase" onClick={() => controller.step(id, 1)}>{horizontal ? '▶' : '▼'}</button>
        </div>
      )
    }
  }
}

// ------------------------------------------------------------------ linked pictures

let pageCssAdded = false

function PictureView({ objectRef, w, h }: { objectRef: ObjectRef; w: number; h: number }) {
  const controller = getObjectsController()
  const version = controller?.getVersion() ?? 0
  const spec = objectRef.spec.type === 'picture' ? objectRef.spec : null
  const layout = useMemo(
    () => (controller && spec ? controller.pictureLayout(objectRef.unitId, objectRef.sheetId, spec) : null),
    // Redrawn whenever the workbook changes (the controller batches that per frame).
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [controller, spec, objectRef.unitId, objectRef.sheetId, version],
  )
  useEffect(() => {
    if (pageCssAdded) return
    pageCssAdded = true
    const style = document.createElement('style')
    style.textContent = PAGE_CSS
    document.head.appendChild(style)
  }, [])
  if (!spec) return null
  if (!layout) return <div className="so-picture so-broken">#REF! {spec.formula}</div>
  const widthPx = layout.width * PX_PER_PT
  const heightPx = layout.height * PX_PER_PT
  return (
    <div className="so-picture" style={{ border: spec.border ? `1px solid ${spec.border}` : undefined }}>
      <div style={{ transform: `scale(${w / Math.max(1, widthPx)}, ${h / Math.max(1, heightPx)})`, transformOrigin: '0 0' }} dangerouslySetInnerHTML={{ __html: renderPageHtml(layout) }} />
    </div>
  )
}
