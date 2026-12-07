/**
 * The floating chart object. Univer mounts one of these per chart drawing and
 * passes the drawing's `data` (the chart spec) as a prop; this component owns
 * one ECharts instance for its whole life, redraws it when the spec, the source
 * cells or its size change, and disposes it on unmount.
 */
import { useCallback, useEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import { createPortal } from 'react-dom'
import type { ChartController, ChartData } from '../controller'
import { getController } from '../current'
import { emptyTable } from '../data'
import { migrateSpec } from '../model'
import { buildOption, emptyOption, type Env } from '../options'
import { type EChart, echarts } from './echarts'
import './chart.css'

export interface ChartFrameProps {
  /** The drawing's payload: `{ spec }`. */
  data?: { spec?: unknown }
  unitId?: string
  floatDomId?: string
}

const NO_DATA: ChartData = { table: emptyTable(), error: null }
const noop = () => () => {}

interface MenuState {
  x: number
  y: number
}

const stop = (event: { stopPropagation(): void }) => event.stopPropagation()

/**
 * Univer forwards pointer and wheel events that reach the chart's wrapper to
 * the grid, which then starts a drag or changes the selection. React events
 * bubble through portals, so the chart's own buttons and menu must stop them,
 * or a press on "Duplicate" would be taken as a press on the grid underneath.
 */
const KEEP_FROM_GRID = { onPointerDown: stop, onPointerUp: stop, onPointerMove: stop, onWheel: stop }

export function ChartFrame({ data, unitId, floatDomId }: ChartFrameProps) {
  const controller = getController()
  const raw = data?.spec
  // The drawing id is the chart id, whatever a hand-edited file says.
  const spec = useMemo(() => {
    const migrated = migrateSpec(raw)
    return migrated && floatDomId ? { ...migrated, id: floatDomId } : migrated
  }, [raw, floatDomId])
  const chartId = spec?.id ?? ''

  const plotRef = useRef<HTMLDivElement>(null)
  const chartRef = useRef<EChart | null>(null)
  const [size, setSize] = useState<Env | null>(null)
  const [menu, setMenu] = useState<MenuState | null>(null)

  const subscribeData = useCallback(
    (listener: () => void) => (controller && chartId ? controller.subscribeData(chartId, listener) : noop()),
    [controller, chartId],
  )
  const chartData = useSyncExternalStore(subscribeData, () => (controller && unitId ? controller.getData(unitId, spec) : NO_DATA))
  const selected = useSyncExternalStore(controller?.subscribeState ?? noop, () => controller?.getSelectedId() === chartId)

  // One ECharts instance for the life of the component.
  useEffect(() => {
    const element = plotRef.current
    if (!element) return
    const chart = echarts.init(element, null, { renderer: 'canvas' })
    chartRef.current = chart
    let frame = 0
    const observer = new ResizeObserver((entries) => {
      const { width, height } = entries[0].contentRect
      if (width < 1 || height < 1) return
      cancelAnimationFrame(frame)
      // Resizing by dragging fires many times per frame; one layout per frame is enough.
      frame = requestAnimationFrame(() => {
        chart.resize({ width, height })
        setSize((current) => (current && current.width === width && current.height === height ? current : { width, height }))
      })
    })
    observer.observe(element)
    return () => {
      cancelAnimationFrame(frame)
      observer.disconnect()
      chartRef.current = null
      chart.dispose()
    }
  }, [])

  // The controller needs the instance for "Download PNG".
  useEffect(() => {
    const chart = chartRef.current
    if (!controller || !chartId || !chart) return
    controller.attachInstance(chartId, chart)
    return () => controller.detachInstance(chartId, chart)
  }, [controller, chartId])

  useEffect(() => {
    const chart = chartRef.current
    if (!chart || !size) return
    const option = !spec
      ? emptyOption('This chart could not be read.')
      : chartData.error
        ? emptyOption(chartData.error)
        : buildOption(spec, chartData.table, size)
    // Replace the previous option on the same instance: no re-creation, no stale series left behind.
    chart.setOption(option, { notMerge: true, lazyUpdate: true })
  }, [spec, chartData, size])

  const openEditor = useCallback(() => {
    if (controller && chartId) {
      controller.select(chartId)
      controller.openEditor(chartId)
    }
  }, [controller, chartId])

  if (!controller) return null

  return (
    <div
      className={`sc-chart${selected ? ' sc-chart--selected' : ''}`}
      onDoubleClick={openEditor}
      // Univer forwards pointer events on the chart to the grid, where a right press opens the
      // cell menu. The chart has its own menu, so the right press stops here.
      onPointerDown={(event) => {
        if (event.button === 2) event.stopPropagation()
      }}
      onContextMenu={(event) => {
        event.preventDefault()
        event.stopPropagation()
        controller.select(chartId)
        setMenu({ x: event.clientX, y: event.clientY })
      }}
    >
      <div ref={plotRef} className="sc-chart__plot" role="img" aria-label={spec?.title || 'Chart'} />
      {selected && (
        <div className="sc-chart__toolbar" onDoubleClick={stop} {...KEEP_FROM_GRID}>
          <button type="button" title="Edit chart" aria-label="Edit chart" onClick={openEditor}>
            <svg viewBox="0 0 16 16" width="14" height="14" aria-hidden="true"><path d="M11.3 2.3a1 1 0 0 1 1.4 0l1 1a1 1 0 0 1 0 1.4L6 12.4l-3 .6.6-3 7.7-7.7z" fill="none" stroke="currentColor" strokeWidth="1.3" strokeLinejoin="round" /></svg>
          </button>
          <button
            type="button"
            title="More actions"
            aria-label="More chart actions"
            aria-haspopup="menu"
            onClick={(event) => {
              const box = event.currentTarget.getBoundingClientRect()
              setMenu({ x: box.right - 168, y: box.bottom + 4 })
            }}
          >
            <svg viewBox="0 0 16 16" width="14" height="14" aria-hidden="true"><circle cx="3.5" cy="8" r="1.2" fill="currentColor" /><circle cx="8" cy="8" r="1.2" fill="currentColor" /><circle cx="12.5" cy="8" r="1.2" fill="currentColor" /></svg>
          </button>
        </div>
      )}
      {menu && <ChartMenu controller={controller} chartId={chartId} position={menu} onClose={() => setMenu(null)} />}
    </div>
  )
}

interface ChartMenuProps {
  controller: ChartController
  chartId: string
  position: MenuState
  onClose(): void
}

/** Right-click menu of a chart. Rendered into the page body so the chart's own box cannot clip it. */
function ChartMenu({ controller, chartId, position, onClose }: ChartMenuProps) {
  const ref = useRef<HTMLDivElement>(null)

  useEffect(() => {
    const close = (event: Event) => {
      if (event instanceof KeyboardEvent && event.key !== 'Escape') return
      if (event.type === 'pointerdown' && ref.current?.contains(event.target as Node)) return
      onClose()
    }
    window.addEventListener('pointerdown', close, true)
    window.addEventListener('keydown', close, true)
    window.addEventListener('wheel', close, true)
    window.addEventListener('blur', close)
    ref.current?.querySelector('button')?.focus()
    return () => {
      window.removeEventListener('pointerdown', close, true)
      window.removeEventListener('keydown', close, true)
      window.removeEventListener('wheel', close, true)
      window.removeEventListener('blur', close)
    }
  }, [onClose])

  const run = (action: () => void) => () => {
    onClose()
    action()
  }
  // Keep the menu on screen near the right and bottom edges.
  const left = Math.max(8, Math.min(position.x, window.innerWidth - 176))
  const top = Math.max(8, Math.min(position.y, window.innerHeight - 150))

  const onKeyDown = (event: React.KeyboardEvent) => {
    if (event.key !== 'ArrowDown' && event.key !== 'ArrowUp') return
    event.preventDefault()
    const items = [...(ref.current?.querySelectorAll('button') ?? [])]
    const index = items.indexOf(document.activeElement as HTMLButtonElement)
    items[(index + (event.key === 'ArrowDown' ? 1 : items.length - 1)) % items.length]?.focus()
  }

  return createPortal(
    <div
      ref={ref}
      className="sc-chart-menu"
      role="menu"
      style={{ left, top }}
      onKeyDown={onKeyDown}
      onContextMenu={(event) => event.preventDefault()}
      {...KEEP_FROM_GRID}
    >
      <button type="button" role="menuitem" onClick={run(() => controller.openEditor(chartId))}>Edit chart</button>
      <button type="button" role="menuitem" onClick={run(() => controller.duplicateChart(chartId))}>Duplicate</button>
      <button type="button" role="menuitem" onClick={run(() => controller.downloadPng(chartId))}>Download PNG</button>
      <div className="sc-chart-menu__separator" role="separator" />
      <button type="button" role="menuitem" className="sc-chart-menu__danger" onClick={run(() => controller.deleteChart(chartId))}>Delete</button>
    </div>,
    document.body,
  )
}
