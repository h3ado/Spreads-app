/**
 * The floating chart object. Univer mounts one of these per chart drawing and
 * passes the drawing's `data` (the chart spec) as a prop; this component owns
 * one ECharts instance for its whole life, redraws it when the spec, the source
 * cells or its size change, and disposes it on unmount.
 */
import { resolvedColorScheme } from '../../app/theme'
import { getPresentActions } from '../../present/sources'
import { Fragment, useCallback, useEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import { createPortal } from 'react-dom'
import type { ChartController, ChartData } from '../controller'
import { getController } from '../current'
import { emptyTable } from '../data'
import { migrateSpec } from '../model'
import { buildOption, emptyOption, type Env } from '../options'
import { BUILT_IN_STYLES } from '../styles/model'
import { loadUserStyles } from '../styles/store'
import { type EChart, echarts } from './echarts'
import { applyFreezeSplit, freezeSplitOf } from './freeze-split'
import './chart.css'

export interface ChartFrameProps {
  /** The drawing's payload: `{ spec }`. */
  data?: { spec?: unknown }
  unitId?: string
  floatDomId?: string
  /** Emits when Univer places the chart's box again: scroll, zoom, freeze, move. */
  hostFloatDomLayout$?: { subscribe(next: () => void): { unsubscribe(): void } }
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

export function ChartFrame({ data, unitId, floatDomId, hostFloatDomLayout$ }: ChartFrameProps) {
  const controller = getController()
  const raw = data?.spec
  // The drawing id is the chart id, whatever a hand-edited file says.
  const spec = useMemo(() => {
    const migrated = migrateSpec(raw)
    return migrated && floatDomId ? { ...migrated, id: floatDomId } : migrated
  }, [raw, floatDomId])
  const chartId = spec?.id ?? ''

  const frameRef = useRef<HTMLDivElement>(null)
  const plotRef = useRef<HTMLDivElement>(null)
  const [chart, setChart] = useState<EChart | null>(null)
  const [size, setSize] = useState<Env | null>(null)
  const [menu, setMenu] = useState<MenuState | null>(null)
  const laidOut = useRef<{ chart: EChart | null; width: number; height: number }>({ chart: null, width: 0, height: 0 })

  const subscribeData = useCallback(
    (listener: () => void) => (controller && chartId ? controller.subscribeData(chartId, listener) : noop()),
    [controller, chartId],
  )
  const chartData = useSyncExternalStore(subscribeData, () => (controller && unitId ? controller.getData(unitId, spec) : NO_DATA))
  const selected = useSyncExternalStore(controller?.subscribeState ?? noop, () => controller?.getSelectedId() === chartId)
  // Univer sizes the chart's box by the sheet zoom. The chart is laid out at its 100% size and
  // scaled to fit, so text and marks zoom with the cells instead of being squeezed into a small box.
  const zoom = useSyncExternalStore(controller?.subscribeState ?? noop, () => (controller && unitId ? controller.zoomOf(unitId, chartId) : 1))
  const mapInfo = useSyncExternalStore(controller?.subscribeState ?? noop, () => (controller && spec?.type === 'map' ? controller.mapStateOf(spec.subtype) : null))
  // Mode and app variant: charts that follow the app theme redraw when either changes.
  const appearance = useSyncExternalStore(controller?.subscribeState ?? noop, () => controller?.getAppearanceKey() ?? 'light|')
  const theme = appearance.startsWith('dark') ? 'dark' : 'light'
  const zoomRef = useRef(zoom)
  zoomRef.current = zoom
  // Draw at the zoomed resolution so a chart at 200% is as sharp as one at 100%.
  const pixelRatio = Math.min(4, Math.max(1, Math.round((window.devicePixelRatio || 1) * zoom * 4) / 4))

  // One ECharts instance for the life of the component (a new one only when the drawing resolution changes).
  useEffect(() => {
    const element = plotRef.current
    if (!element) return
    const instance = echarts.init(element, null, { renderer: 'canvas', devicePixelRatio: pixelRatio })
    setChart(instance)
    return () => {
      setChart(null)
      instance.dispose()
    }
  }, [pixelRatio])

  // Follow the size of the box: the user drags its handles, or the sheet is zoomed.
  useEffect(() => {
    const frameElement = frameRef.current
    // The box Univer sizes; the frame itself gets shorter while it slides under a freeze line.
    const element = frameElement?.parentElement
    if (!frameElement || !element) return
    let frame = 0
    const measure = () => {
      const scale = zoomRef.current || 1
      const borderX = frameElement.offsetWidth - frameElement.clientWidth
      const borderY = frameElement.offsetHeight - frameElement.clientHeight
      const width = Math.round((element.clientWidth - borderX) / scale)
      const height = Math.round((element.clientHeight - borderY) / scale)
      if (width < 1 || height < 1) return
      setSize((current) => (current && current.width === width && current.height === height ? current : { width, height }))
    }
    const observer = new ResizeObserver(() => {
      cancelAnimationFrame(frame)
      // Resizing by dragging fires many times per frame; one layout per frame is enough.
      frame = requestAnimationFrame(measure)
    })
    observer.observe(element)
    measure()
    return () => {
      cancelAnimationFrame(frame)
      observer.disconnect()
    }
  }, [zoom])

  // A click on a bar, point or slice picks it for the editor's Series tab.
  useEffect(() => {
    if (!controller || !chartId || !chart) return
    const onClick = (params: { seriesName?: string; dataIndex?: number; componentType?: string }) => {
      if (params.componentType !== 'series' || params.dataIndex === undefined) return
      controller.pickPoint(chartId, params.seriesName ?? '', params.dataIndex)
    }
    chart.on('click', onClick)
    return () => {
      chart.off('click', onClick)
    }
  }, [controller, chartId, chart])

  // The controller needs the instance for "Download PNG".
  useEffect(() => {
    if (!controller || !chartId || !chart) return
    controller.attachInstance(chartId, chart)
    return () => controller.detachInstance(chartId, chart)
  }, [controller, chartId, chart])

  useEffect(() => {
    if (!chart || !size) return
    // Resizing redraws everything, so do it only when the size (or the instance) really changed.
    const laid = laidOut.current
    if (laid.chart !== chart || laid.width !== size.width || laid.height !== size.height) {
      chart.resize({ width: size.width, height: size.height })
      laidOut.current = { chart, width: size.width, height: size.height }
    }
    const option = !spec
      ? emptyOption('This chart could not be read.')
      : chartData.error
        ? emptyOption(chartData.error)
        : buildOption(spec, chartData.table, { ...size, refs: chartData.refs, linkedTitle: chartData.linkedTitle, regions: mapInfo?.regions, mapError: mapInfo?.error })
    // Replace the previous option on the same instance: no re-creation, no stale series left behind.
    chart.setOption(option, { notMerge: true, lazyUpdate: true })
  }, [chart, spec, chartData, size, appearance, mapInfo])

  // Over a freeze line: the frozen part stays, the rest scrolls under it (freeze-split.ts).
  useEffect(() => {
    const frame = frameRef.current
    const plot = plotRef.current
    if (!controller || !unitId || !chart || !frame || !plot || !hostFloatDomLayout$) return
    const place = () => applyFreezeSplit(frame, plot, controller.freezeSplit(unitId, chartId, freezeSplitOf), zoom)
    const placed = hostFloatDomLayout$.subscribe(place)
    // Redrawn (new values, a hover): the copied part follows.
    const redrawn = () => {
      if (frame.querySelector(':scope > .sc-chart__frozen')) place()
    }
    chart.on('rendered', redrawn)
    return () => {
      placed.unsubscribe()
      chart.off('rendered', redrawn)
      applyFreezeSplit(frame, plot, null, zoom)
    }
  }, [controller, unitId, chartId, chart, zoom, hostFloatDomLayout$])

  const openEditor = useCallback(() => {
    if (controller && chartId) {
      controller.select(chartId)
      controller.openEditor(chartId)
    }
  }, [controller, chartId])

  if (!controller) return null

  return (
    <div
      ref={frameRef}
      className={`sc-chart${selected ? ' sc-chart--selected' : ''}${theme === 'dark' ? ' sc-chart--dark' : ''}`}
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
      <div
        ref={plotRef}
        className="sc-chart__plot"
        role="img"
        aria-label={spec?.title || 'Chart'}
        style={size ? { width: size.width, height: size.height, transform: zoom === 1 ? undefined : `scale(${zoom})` } : undefined}
      />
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

  const [stylesOpen, setStylesOpen] = useState(false)
  const menuRef = useRef<HTMLDivElement>(null)
  const trigger = useRef<HTMLButtonElement>(null)
  const submenu = useRef<HTMLDivElement>(null)
  const run = (action: () => void) => () => {
    onClose()
    action()
  }
  // Keep the menu on screen near the right and bottom edges.
  const left = Math.max(8, Math.min(position.x, window.innerWidth - 176))
  const top = Math.max(8, Math.min(position.y, window.innerHeight - 290))
  // The style list opens to the right, or to the left when there is no room.
  const flip = left + 176 + 196 > window.innerWidth
  const styles = stylesOpen ? [...BUILT_IN_STYLES.map((style) => ({ ...style, mine: false })), ...loadUserStyles().map((style) => ({ ...style, mine: true }))] : []
  const current = controller.find(chartId)?.spec.style?.id

  useEffect(() => {
    if (stylesOpen) submenu.current?.querySelector('button')?.focus()
  }, [stylesOpen])

  const onKeyDown = (event: React.KeyboardEvent) => {
    const active = document.activeElement as HTMLButtonElement | null
    const inSub = !!active && !!submenu.current?.contains(active)
    if (event.key === 'ArrowRight' && active === trigger.current) {
      event.preventDefault()
      setStylesOpen(true)
      return
    }
    if ((event.key === 'ArrowLeft' || event.key === 'Escape') && inSub) {
      event.preventDefault()
      event.stopPropagation()
      setStylesOpen(false)
      trigger.current?.focus()
      return
    }
    if (event.key !== 'ArrowDown' && event.key !== 'ArrowUp') return
    event.preventDefault()
    const scope = inSub ? submenu.current : menuRef.current
    const items = [...(scope?.querySelectorAll<HTMLButtonElement>(':scope > button') ?? [])]
    const index = items.indexOf(active as HTMLButtonElement)
    items[(index + (event.key === 'ArrowDown' ? 1 : items.length - 1)) % items.length]?.focus()
  }

  const dark = resolvedColorScheme() === 'dark' ? ' sc-chart-menu--dark' : ''
  return createPortal(
    // The menu and its style list are siblings in one host, so neither menu nests in the other.
    <div
      ref={ref}
      className="sc-chart-menu-host"
      style={{ left, top }}
      onKeyDown={onKeyDown}
      onContextMenu={(event) => event.preventDefault()}
      {...KEEP_FROM_GRID}
    >
      <div ref={menuRef} className={`sc-chart-menu${dark}`} role="menu" aria-label="Chart actions">
        <button type="button" role="menuitem" onClick={run(() => controller.openEditor(chartId))}>Edit chart</button>
        <button type="button" role="menuitem" onClick={run(() => controller.duplicateChart(chartId))}>Duplicate</button>
        <button
          ref={trigger}
          type="button"
          role="menuitem"
          aria-haspopup="menu"
          aria-expanded={stylesOpen}
          className="sc-chart-menu__parent"
          onClick={() => setStylesOpen((open) => !open)}
        >
          Chart style<span aria-hidden="true">›</span>
        </button>
        <button type="button" role="menuitem" onClick={run(() => controller.downloadPng(chartId))}>Download PNG</button>
        <button type="button" role="menuitem" onClick={run(() => void getPresentActions()?.copyChartPicture(chartId))}>Copy as picture</button>
        <button type="button" role="menuitem" onClick={run(() => getPresentActions()?.openExport('pptx', { type: 'chart', id: chartId }))}>Export to PowerPoint…</button>
        <button type="button" role="menuitem" onClick={run(() => getPresentActions()?.openExport('docx', { type: 'chart', id: chartId }))}>Export to Word…</button>
        <div className="sc-chart-menu__separator" role="separator" />
        <button type="button" role="menuitem" className="sc-chart-menu__danger" onClick={run(() => controller.deleteChart(chartId))}>Delete</button>
      </div>
      {stylesOpen && (
        <div ref={submenu} className={`sc-chart-menu${dark} sc-chart-menu__sub${flip ? ' sc-chart-menu__sub--left' : ''}`} role="menu" aria-label="Chart style">
          {styles.map((style, i) => (
            <Fragment key={style.id}>
              {style.mine && !styles[i - 1]?.mine && <div className="sc-chart-menu__separator" role="separator" />}
              <button
                type="button"
                role="menuitemradio"
                aria-checked={current === style.id}
                onClick={run(() => controller.applyChartStyle([chartId], style, { label: `Chart style: ${style.name}` }))}
              >
                <span className="sc-chart-menu__swatches" aria-hidden="true">
                  {style.values.palette.slice(0, 4).map((color, k) => <span key={k} style={{ background: color }} />)}
                </span>
                {style.name}
              </button>
            </Fragment>
          ))}
        </div>
      )}
    </div>,
    document.body,
  )
}
