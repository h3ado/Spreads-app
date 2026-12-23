/**
 * The chart editor shown in the side panel. It edits whichever chart the
 * controller says is being edited; every control calls `updateChart`, which is
 * one undoable mutation, so changes apply live and Cmd/Ctrl+Z steps back
 * through them.
 */
import { resolvedColorScheme } from '../../app/theme'
import { type KeyboardEvent, useCallback, useRef, useState, useSyncExternalStore } from 'react'
import { getController } from '../current'
import { type ChartSpec, subtypeLabel } from '../model'
import { DataPanel, ElementsPanel, type PanelProps, StylePanel, TypePanel } from './panels'
import { SeriesPanel } from './series'
import './editor.css'

const TABS = [
  { id: 'type', label: 'Type', Panel: TypePanel },
  { id: 'data', label: 'Data', Panel: DataPanel },
  { id: 'series', label: 'Series', Panel: SeriesPanel },
  { id: 'elements', label: 'Elements', Panel: ElementsPanel },
  { id: 'style', label: 'Style', Panel: StylePanel },
] as const

type TabId = typeof TABS[number]['id']

const noop = () => () => {}

export function editorClass(): string {
  // The panel follows the app, not the sheet: the Dark theme has dark panels and light charts on a white sheet.
  return resolvedColorScheme() === 'dark' ? 'sc-editor sc-editor--dark' : 'sc-editor'
}

export function ChartEditor() {
  const controller = getController()
  // Re-render on any chart, selection or data change the controller reports.
  useSyncExternalStore(controller?.subscribeState ?? noop, controller?.getVersion ?? (() => 0))
  const [tab, setTab] = useState<TabId>('type')
  const tabs = useRef<HTMLDivElement>(null)

  const chartId = controller?.getEditor().chartId ?? null
  const chart = controller?.find(chartId) ?? null

  const update = useCallback<PanelProps['update']>((change: Partial<ChartSpec> | ((spec: ChartSpec) => ChartSpec)) => {
    if (controller && chartId) controller.updateChart(chartId, change)
  }, [controller, chartId])

  if (!controller || !chart) {
    return <div className={editorClass()}><p className="sc-editor__empty">Select a chart to edit it.</p></div>
  }

  const { table, error } = controller.getData(chart.unitId, chart.spec)
  const active = TABS.find((entry) => entry.id === tab) ?? TABS[0]

  const onTabKey = (event: KeyboardEvent) => {
    if (event.key !== 'ArrowRight' && event.key !== 'ArrowLeft') return
    event.preventDefault()
    const index = TABS.findIndex((entry) => entry.id === tab)
    const next = TABS[(index + (event.key === 'ArrowRight' ? 1 : TABS.length - 1)) % TABS.length]
    setTab(next.id)
    tabs.current?.querySelector<HTMLButtonElement>(`[data-tab="${next.id}"]`)?.focus()
  }

  // Keys pressed in the panel stay in the panel, so typing a title never reaches the grid.
  // Undo and redo are the exception: outside a text field they act on the workbook, where
  // every chart change is one step. Inside a text field the browser undoes the typing.
  const onKeyDown = (event: KeyboardEvent) => {
    event.stopPropagation()
    const target = event.target as HTMLElement
    const typing = target.tagName === 'TEXTAREA' || (target instanceof HTMLInputElement && target.type === 'text')
    if (typing || !(event.metaKey || event.ctrlKey) || event.altKey) return
    const key = event.key.toLowerCase()
    if (key === 'z') {
      event.preventDefault()
      if (event.shiftKey) controller.redo()
      else controller.undo()
    } else if (key === 'y') {
      event.preventDefault()
      controller.redo()
    }
  }

  return (
    <div className={editorClass()} onKeyDown={onKeyDown}>
      <div className="sc-editor__summary">{subtypeLabel(chart.spec.type, chart.spec.subtype)}</div>
      <div ref={tabs} className="sc-tabs" role="tablist" aria-label="Chart settings" onKeyDown={onTabKey}>
        {TABS.map((entry) => (
          <button
            key={entry.id}
            type="button"
            role="tab"
            id={`sc-tab-${entry.id}`}
            data-tab={entry.id}
            aria-selected={entry.id === active.id}
            aria-controls="sc-tabpanel"
            tabIndex={entry.id === active.id ? 0 : -1}
            className={`sc-tabs__tab${entry.id === active.id ? ' sc-tabs__tab--active' : ''}`}
            onClick={() => setTab(entry.id)}
          >
            {entry.label}
          </button>
        ))}
      </div>
      <div id="sc-tabpanel" className="sc-editor__panel" role="tabpanel" aria-labelledby={`sc-tab-${active.id}`}>
        {error && <p className="sc-editor__error" role="alert">{error}</p>}
        <active.Panel controller={controller} chart={chart} table={table} update={update} />
      </div>
    </div>
  )
}
