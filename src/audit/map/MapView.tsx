/**
 * The Model Map drawing: swimlanes per sheet, blocks as boxes coloured by role,
 * dependencies as curves whose width grows with the number of formulas behind
 * them. Drag to pan, wheel (or the buttons) to zoom, click a block to select its
 * cells, hover for its formulas. Exports the whole map as SVG or PNG, with the
 * colours of the current (light or dark) theme written into the file.
 */
import { type PointerEvent as ReactPointerEvent, useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState, useSyncExternalStore, type WheelEvent as ReactWheelEvent } from 'react'
import type { MapEdge, MapNode, ModelMap } from './model'
import { getMapController, type MapController } from './runtime'

const PER_SHEET_CHOICES = [10, 20, 30, 60, 120]
const ROLE_NAMES = { input: 'Inputs', calc: 'Calculations', output: 'Outputs' } as const
const MIN_SCALE = 0.1
const MAX_SCALE = 3

interface View {
  x: number
  y: number
  scale: number
}

const clip = (text: string, length: number) => (text.length > length ? `${text.slice(0, length - 1)}…` : text)

function edgePath(map: ModelMap, edge: MapEdge): string {
  const a = map.nodes[edge.from]
  const b = map.nodes[edge.to]
  if (!edge.back) {
    const x1 = a.x + a.width
    const y1 = a.y + a.height / 2
    const x2 = b.x - 6
    const y2 = b.y + b.height / 2
    const bend = Math.max(30, (x2 - x1) / 2)
    return `M${x1},${y1} C${x1 + bend},${y1} ${x2 - bend},${y2} ${x2},${y2}`
  }
  // Leftward (a loop, or a block reading one further right): an arc under both boxes.
  const x1 = a.x + a.width / 2
  const y1 = a.y + a.height
  const x2 = b.x + b.width / 2
  const y2 = b.y + b.height + 6
  const drop = 40 + Math.abs(x1 - x2) * 0.15
  return `M${x1},${y1} C${x1},${Math.max(y1, y2) + drop} ${x2},${Math.max(y1, y2) + drop} ${x2},${y2}`
}

const strokeFor = (count: number) => Math.min(7, 1 + Math.log2(count))

function download(blob: Blob, name: string): void {
  const url = URL.createObjectURL(blob)
  const link = document.createElement('a')
  link.href = url
  link.download = name
  document.body.appendChild(link)
  link.click()
  link.remove()
  setTimeout(() => URL.revokeObjectURL(url), 1000)
}

const STYLE_PROPS = ['fill', 'stroke', 'stroke-width', 'stroke-dasharray', 'opacity', 'fill-opacity', 'stroke-opacity', 'font-size', 'font-family', 'font-weight', 'font-style', 'text-anchor', 'dominant-baseline'] as const

/** `color(srgb …)` and `color-mix(…)` (what browsers compute for mixed colours) as plain rgb(), which every SVG viewer reads. */
function plainColour(value: string): string {
  if (!/^color(-mix)?\(/.test(value)) return value
  const canvas = document.createElement('canvas')
  canvas.width = 1
  canvas.height = 1
  const context = canvas.getContext('2d', { willReadFrequently: true })
  if (!context) return value
  context.fillStyle = value
  context.fillRect(0, 0, 1, 1)
  const [r, g, b, a] = context.getImageData(0, 0, 1, 1).data
  return a === 255 ? `rgb(${r}, ${g}, ${b})` : `rgba(${r}, ${g}, ${b}, ${(a / 255).toFixed(3)})`
}

/** The whole map (not just the part in view) as a standalone SVG document, theme colours resolved. */
export function serializeMap(svg: SVGSVGElement, map: ModelMap, background: string): string {
  const clone = svg.cloneNode(true) as SVGSVGElement
  const source = [svg, ...svg.querySelectorAll('*')] as Element[]
  const target = [clone, ...clone.querySelectorAll('*')] as Element[]
  source.forEach((element, i) => {
    const style = getComputedStyle(element)
    const out = target[i]
    for (const prop of STYLE_PROPS) {
      const value = style.getPropertyValue(prop)
      if (value) out.setAttribute(prop, prop === 'fill' || prop === 'stroke' ? plainColour(value) : value)
    }
    out.removeAttribute('class')
  })
  // Nothing hovered or dimmed in the file.
  clone.querySelectorAll('[data-dim]').forEach((element) => element.setAttribute('opacity', '1'))
  clone.setAttribute('xmlns', 'http://www.w3.org/2000/svg')
  clone.setAttribute('viewBox', `0 0 ${map.width} ${map.height}`)
  clone.setAttribute('width', String(map.width))
  clone.setAttribute('height', String(map.height))
  clone.removeAttribute('style')
  const backdrop = document.createElementNS('http://www.w3.org/2000/svg', 'rect')
  backdrop.setAttribute('x', '0')
  backdrop.setAttribute('y', '0')
  backdrop.setAttribute('width', String(map.width))
  backdrop.setAttribute('height', String(map.height))
  backdrop.setAttribute('fill', background)
  clone.insertBefore(backdrop, clone.firstChild)
  return `<?xml version="1.0" encoding="UTF-8"?>\n${new XMLSerializer().serializeToString(clone)}`
}

export async function svgToPng(text: string, width: number, height: number): Promise<Blob> {
  // Two pixels per unit for a sharp picture, within what canvases allow.
  const scale = Math.max(0.25, Math.min(2, 12_000 / Math.max(width, height)))
  const url = URL.createObjectURL(new Blob([text], { type: 'image/svg+xml' }))
  try {
    const image = new Image()
    await new Promise<void>((resolve, reject) => {
      image.onload = () => resolve()
      image.onerror = () => reject(new Error('The map could not be drawn as a picture.'))
      image.src = url
    })
    const canvas = document.createElement('canvas')
    canvas.width = Math.ceil(width * scale)
    canvas.height = Math.ceil(height * scale)
    const context = canvas.getContext('2d')
    if (!context) throw new Error('This browser cannot draw pictures.')
    context.scale(scale, scale)
    context.drawImage(image, 0, 0, width, height)
    return await new Promise<Blob>((resolve, reject) => canvas.toBlob((blob) => (blob ? resolve(blob) : reject(new Error('The picture could not be made.'))), 'image/png'))
  } finally {
    URL.revokeObjectURL(url)
  }
}

function useController(): MapController | null {
  const controller = getMapController()
  useSyncExternalStore(controller?.subscribe ?? (() => () => {}), controller?.getVersion ?? (() => 0))
  return controller
}

export function MapView() {
  const controller = useController()
  const state = controller?.state
  const map = state?.map ?? null
  const canvasRef = useRef<HTMLDivElement>(null)
  const svgRef = useRef<SVGSVGElement>(null)
  const [size, setSize] = useState({ width: 900, height: 520 })
  const [view, setView] = useState<View>({ x: 0, y: 0, scale: 1 })
  const [hover, setHover] = useState<{ node: MapNode; x: number; y: number } | null>(null)
  const drag = useRef<{ x: number; y: number; view: View; moved: boolean } | null>(null)
  const fittedFor = useRef<ModelMap | null>(null)

  useLayoutEffect(() => {
    const element = canvasRef.current
    if (!element) return
    const observer = new ResizeObserver(() => setSize({ width: element.clientWidth || 900, height: element.clientHeight || 520 }))
    observer.observe(element)
    setSize({ width: element.clientWidth || 900, height: element.clientHeight || 520 })
    return () => observer.disconnect()
  }, [])

  const fit = useCallback(() => {
    if (!map) return
    const scale = Math.max(MIN_SCALE, Math.min(1, size.width / map.width, size.height / map.height))
    setView({ scale, x: Math.min(0, (map.width - size.width / scale) / 2), y: 0 })
  }, [map, size])

  // A new map starts fitted to the window.
  useEffect(() => {
    if (map && fittedFor.current !== map) {
      fittedFor.current = map
      fit()
    }
  }, [map, fit])

  const zoom = (factor: number, cx = size.width / 2, cy = size.height / 2) => {
    setView((v) => {
      const scale = Math.max(MIN_SCALE, Math.min(MAX_SCALE, v.scale * factor))
      // Keep the point under the cursor where it is.
      const px = v.x + cx / v.scale
      const py = v.y + cy / v.scale
      return { scale, x: px - cx / scale, y: py - cy / scale }
    })
  }

  const onWheel = (event: ReactWheelEvent) => {
    const box = canvasRef.current!.getBoundingClientRect()
    zoom(event.deltaY < 0 ? 1.15 : 1 / 1.15, event.clientX - box.left, event.clientY - box.top)
  }
  const onPointerDown = (event: ReactPointerEvent) => {
    if (event.button !== 0) return
    drag.current = { x: event.clientX, y: event.clientY, view, moved: false }
  }
  const onPointerMove = (event: ReactPointerEvent) => {
    const d = drag.current
    if (!d) return
    const dx = event.clientX - d.x
    const dy = event.clientY - d.y
    if (!d.moved && Math.hypot(dx, dy) < 4) return
    if (!d.moved) (event.currentTarget as HTMLElement).setPointerCapture(event.pointerId)
    d.moved = true
    setHover(null)
    setView({ ...d.view, x: d.view.x - dx / d.view.scale, y: d.view.y - dy / d.view.scale })
  }
  const onPointerUp = () => {
    drag.current = null
  }
  const clickNode = (node: MapNode) => {
    if (drag.current?.moved) return
    controller?.select(node)
  }

  const hot = useMemo(() => {
    if (!hover || !map) return null
    const edges = new Set<MapEdge>()
    const nodes = new Set<number>([hover.node.id])
    for (const edge of map.edges) {
      if (edge.from === hover.node.id || edge.to === hover.node.id) {
        edges.add(edge)
        nodes.add(edge.from)
        nodes.add(edge.to)
      }
    }
    return { edges, nodes }
  }, [hover, map])

  const exportAs = async (kind: 'svg' | 'png') => {
    if (!map || !svgRef.current || !controller) return
    await controller.guard(async () => {
      const background = getComputedStyle(canvasRef.current!).backgroundColor || '#ffffff'
      const text = serializeMap(svgRef.current!, map, background)
      const name = `${(controller.engine.univerAPI.getActiveWorkbook()?.getName() || 'Workbook').replace(/[\\/:*?"<>|]+/g, ' ').trim()} model map`
      if (kind === 'svg') download(new Blob([text], { type: 'image/svg+xml' }), `${name}.svg`)
      else download(await svgToPng(text, map.width, map.height), `${name}.png`)
    })
  }

  if (!controller || !state) return <div className="mm-root">The model map is not available.</div>
  const incoming = (node: MapNode) => map?.edges.filter((edge) => edge.to === node.id).reduce((n, edge) => n + edge.count, 0) ?? 0
  const outgoing = (node: MapNode) => map?.edges.filter((edge) => edge.from === node.id).reduce((n, edge) => n + edge.count, 0) ?? 0

  return (
    <div className="mm-root" onKeyDown={(event) => event.stopPropagation()}>
      <div className="mm-bar">
        <button type="button" onClick={() => void controller.refresh()} disabled={state.loading}>{state.loading ? 'Building…' : 'Refresh'}</button>
        <button type="button" onClick={fit} disabled={!map}>Fit</button>
        <button type="button" onClick={() => zoom(1 / 1.25)} disabled={!map} aria-label="Zoom out">−</button>
        <button type="button" onClick={() => zoom(1.25)} disabled={!map} aria-label="Zoom in">+</button>
        <label className="mm-bar__field">
          Blocks per sheet
          <select value={state.perSheet} onChange={(event) => controller.setPerSheet(Number(event.target.value))}>
            {PER_SHEET_CHOICES.map((n) => <option key={n} value={n}>{n}</option>)}
          </select>
        </label>
        <span className="mm-bar__spacer" />
        <button type="button" onClick={() => void exportAs('svg')} disabled={!map}>Export SVG</button>
        <button type="button" onClick={() => void exportAs('png')} disabled={!map}>Export PNG</button>
      </div>
      <div className="mm-status" role="status">
        {state.error ? <span className="mm-status__error">{state.error}</span> : map ? (
          <>
            {map.stats.formulas.toLocaleString('en-US')} formulas and {map.stats.inputs.toLocaleString('en-US')} input cells in {map.stats.blocks.toLocaleString('en-US')} blocks
            {map.stats.folded ? `, ${map.stats.folded.toLocaleString('en-US')} folded` : ''}; {map.edges.length} links; built in {state.ms ?? map.stats.ms.total} ms.
            {state.stale && <span className="mm-status__stale"> The workbook has changed: Refresh to update.</span>}
          </>
        ) : state.loading ? 'Building the map…' : ''}
        <span className="mm-legend">
          <span className="mm-legend__item mm-legend__item--input">Inputs</span>
          <span className="mm-legend__item mm-legend__item--calc">Calculations</span>
          <span className="mm-legend__item mm-legend__item--output">Outputs</span>
        </span>
      </div>
      <div
        ref={canvasRef}
        className="mm-canvas"
        onWheel={onWheel}
        onPointerDown={onPointerDown}
        onPointerMove={onPointerMove}
        onPointerUp={onPointerUp}
        onPointerCancel={onPointerUp}
        onMouseLeave={() => setHover(null)}
      >
        {map && !map.nodes.length && <div className="mm-empty">No formulas yet: the map shows blocks of inputs, calculations and outputs once the workbook has formulas.</div>}
        {map && (
          <svg
            ref={svgRef}
            className="mm-svg"
            width={size.width}
            height={size.height}
            viewBox={`${view.x} ${view.y} ${size.width / view.scale} ${size.height / view.scale}`}
            role="img"
            aria-label="Model map"
          >
            <defs>
              <marker id="mm-arrow" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="9" markerHeight="9" markerUnits="userSpaceOnUse" orient="auto-start-reverse">
                <path className="mm-arrowhead" d="M0,0 L10,5 L0,10 z" />
              </marker>
            </defs>
            {map.lanes.map((lane, i) => (
              <g key={lane.sheetId}>
                <rect className={`mm-lane${i % 2 ? ' mm-lane--alt' : ''}`} x={4} y={lane.y} width={map.width - 8} height={lane.height} rx={8} />
                <text className="mm-lane__title" x={18} y={lane.y + 20}>{clip(lane.name, 20)}</text>
                <text className="mm-lane__meta" x={18} y={lane.y + 36}>{lane.blocks} block{lane.blocks === 1 ? '' : 's'}</text>
              </g>
            ))}
            {map.edges.map((edge, i) => {
              const dim = hot && !hot.edges.has(edge)
              const path = edgePath(map, edge)
              const a = map.nodes[edge.from]
              const b = map.nodes[edge.to]
              return (
                <g key={i} data-dim={dim ? '1' : undefined} opacity={dim ? 0.12 : 1}>
                  <path className={`mm-edge${edge.back ? ' mm-edge--back' : ''}${hot?.edges.has(edge) ? ' mm-edge--hot' : ''}`} d={path} strokeWidth={strokeFor(edge.count)} markerEnd="url(#mm-arrow)" />
                  {edge.count > 1 && !edge.back && (
                    <text className="mm-edge__count" x={(a.x + a.width + b.x) / 2} y={(a.y + b.y + a.height) / 2 - 4}>{edge.count.toLocaleString('en-US')}</text>
                  )}
                </g>
              )
            })}
            {map.nodes.map((node) => {
              const dim = hot && !hot.nodes.has(node.id)
              return (
                <g
                  key={node.id}
                  className={`mm-node mm-node--${node.role}${node.folded ? ' mm-node--folded' : ''}`}
                  transform={`translate(${node.x},${node.y})`}
                  data-dim={dim ? '1' : undefined}
                  opacity={dim ? 0.35 : 1}
                  onClick={() => clickNode(node)}
                  onMouseEnter={(event) => {
                    const box = canvasRef.current!.getBoundingClientRect()
                    if (!drag.current?.moved) setHover({ node, x: event.clientX - box.left, y: event.clientY - box.top })
                  }}
                  onMouseLeave={() => setHover(null)}
                >
                  <title>{`${node.label} (${controller.sheetName(node.sheetId)}!${node.address})`}</title>
                  <rect className="mm-node__box" width={node.width} height={node.height} rx={6} />
                  <rect className="mm-node__band" width={5} height={node.height} rx={2} />
                  <text className="mm-node__label" x={12} y={20}>{clip(node.label, 26)}</text>
                  <text className="mm-node__meta" x={12} y={38}>{clip(`${node.address} · ${node.cells.toLocaleString('en-US')} cell${node.cells === 1 ? '' : 's'}`, 32)}</text>
                </g>
              )
            })}
          </svg>
        )}
        {hover && map && (
          <div className="mm-tip" style={{ left: Math.min(hover.x + 14, size.width - 330), top: Math.min(hover.y + 14, size.height - 140) }}>
            <div className="mm-tip__title">{hover.node.label}</div>
            <div className="mm-tip__meta">{ROLE_NAMES[hover.node.role]} · {controller.sheetName(hover.node.sheetId)}!{hover.node.address} · {hover.node.cells.toLocaleString('en-US')} cells</div>
            <div className="mm-tip__meta">Reads {incoming(hover.node).toLocaleString('en-US')} · read by {outgoing(hover.node).toLocaleString('en-US')} (formula links)</div>
            {hover.node.examples.length > 0 && (
              <ul className="mm-tip__examples">
                {hover.node.examples.map((example) => <li key={example}>{example}</li>)}
              </ul>
            )}
            <div className="mm-tip__hint">Click to select these cells.</div>
          </div>
        )}
      </div>
    </div>
  )
}
