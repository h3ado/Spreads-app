/**
 * The phone layout (src/phone/layout.ts decides when): a lazy chunk the app shell loads only
 * when it is needed, so desktop start-up never pays for it.
 *
 * - A compact top bar: the workbook's name, undo/redo, search and a ⋯ menu with the file
 *   bar's commands (New, Open, Save, Share, Version History, Export, Customise, Report a
 *   problem); under it the active cell with an Edit button.
 * - The grid (Univer's canvas), with touch gestures (../gestures.ts).
 * - A strip of sheet tabs plus a sheet list, above
 * - the bottom sheet of tools (./BottomSheet.tsx) in place of the ribbon.
 * - The cell editor sheet (./EditorSheet.tsx), the long-press cell actions, the sheet list
 *   and the slicer panel as modal sheets.
 *
 * Everything acts through the same Univer commands the desktop UI uses (../actions.ts).
 * The ribbon, file bar, formula bar and Univer's footer stay mounted but hidden
 * (`html[data-layout=phone]` in app.css), so switching layouts never rebuilds the grid.
 */
import type { FUniver } from '@univerjs/presets'
import { ISheetDrawingService } from '@univerjs/preset-sheets-drawing'
import { type ReactNode, useCallback, useEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import { createPortal } from 'react-dom'
import type { SpreadsheetEngine } from '../../univer/setup'
import { getUiSettings, subscribeUiSettings } from '../../app/ui-settings'
import { useDashboard } from '../../dashboard/current'
import { activateSheet, activeCell, FILLS, isFrozen, NUMBER_FORMATS, run, setFill, setNumberFormat, setZoom, sheetList, toggleFreeze, writeCell, zoomOf, type CommandName } from '../actions'
import { installGestures } from '../gestures'
import { ignoreProblem, lintCell } from '../../lint/context'
import { BottomSheet, type SheetGroup } from './BottomSheet'
import { EditorSheet } from './EditorSheet'
import { PhIcon } from './icons'
import { PhoneDialog } from './PhoneDialog'
import { SlicerPanel } from './SlicerPanel'
import type { SheetSnap } from '../sheet-state'
import './phone.css'

export type PhoneExport = 'xlsx' | 'csv' | 'ods' | 'html' | 'md' | 'pdf'

export interface PhoneShellActions {
  /** The Home page: all your files (src/app/home). */
  home?(): void
  newWorkbook(): void
  newFromTemplate(): void
  open(): void
  save(): void
  saveAs(): void
  share(): void
  versions(): void
  exportAs(format: PhoneExport): void
  customise(): void
  report(): void
  /** The command palette: every command of the desktop ribbon, by name. */
  commands(): void
}

export interface PhoneShellProps {
  engine: SpreadsheetEngine | null
  /** The element Univer's grid is mounted in. */
  grid: HTMLElement | null
  /** Where the sheet strip and the bottom sheet go (after the grid in the page). */
  bottom: HTMLElement | null
  name: string
  dirty: boolean
  status: { kind: 'info' | 'error'; text: string } | null
  actions: PhoneShellActions
  notify(text: string, kind?: 'info' | 'error'): void
}

type Overlay =
  | { kind: 'editor'; ref: string; sheetName: string; value: unknown; formula: string }
  | { kind: 'cell-actions' }
  | { kind: 'sheets' }
  | { kind: 'slicers' }
  | { kind: 'formats' }
  | { kind: 'fills' }
  | null

/** Re-renders after anything happens in the grid (a command ran), at most once a frame. */
function useGridVersion(api: FUniver | null): number {
  const [version, setVersion] = useState(0)
  useEffect(() => {
    if (!api) return
    let frame: number | null = null
    const bump = () => {
      if (frame !== null) return
      frame = requestAnimationFrame(() => {
        frame = null
        setVersion((v) => v + 1)
      })
    }
    const subs = [api.addEvent(api.Event.CommandExecuted, bump), api.addEvent(api.Event.ActiveSheetChanged, bump)]
    bump()
    return () => {
      if (frame !== null) cancelAnimationFrame(frame)
      subs.forEach((sub) => sub.dispose())
    }
  }, [api])
  return version
}

function reduceMotion(): boolean {
  return document.documentElement.hasAttribute('data-reduce-motion')
}

const MENU_EXPORTS: Array<{ format: PhoneExport; label: string }> = [
  { format: 'xlsx', label: 'Excel workbook (.xlsx)' },
  { format: 'csv', label: 'Current sheet as CSV' },
  { format: 'ods', label: 'OpenDocument (.ods)' },
  { format: 'html', label: 'Web page (.html)' },
  { format: 'md', label: 'Markdown (.md)' },
  { format: 'pdf', label: 'PDF…' },
]

function Tool({ icon, label, onClick, pressed, disabled }: { icon: ReactNode; label: string; onClick: () => void; pressed?: boolean; disabled?: boolean }) {
  return (
    <button type="button" className={`ph-tool${pressed ? ' is-on' : ''}`} aria-pressed={pressed} disabled={disabled} onClick={onClick}>
      {icon}
      <span className="ph-tool__label">{label}</span>
    </button>
  )
}

export default function PhoneShell({ engine, grid, bottom, name, dirty, status, actions, notify }: PhoneShellProps) {
  const api = engine?.univerAPI ?? null
  const settings = useSyncExternalStore(subscribeUiSettings, getUiSettings)
  const version = useGridVersion(api)
  const dashboard = useDashboard()
  const dashboardOn = !!dashboard?.mode.state.active
  const [overlay, setOverlay] = useState<Overlay>(null)
  // Formula checks for the cell being edited (the same engine and Ignore list as the desktop editor).
  const editorRef = overlay?.kind === 'editor' ? overlay.ref : null
  const editorLint = useMemo(() => {
    if (!editorRef || !engine || !api) return null
    try {
      const workbook = api.getActiveWorkbook()
      const sheet = workbook?.getActiveSheet()
      const range = sheet?.getRange(editorRef)
      if (!workbook || !sheet || !range) return null
      const at = { unitId: workbook.getId(), sheetId: sheet.getSheetId(), row: range.getRow(), column: range.getColumn() }
      const injector = engine.univer.__getInjector()
      return { check: (text: string, caret?: number) => lintCell(injector, at, text, caret), ignore: (problem: Parameters<typeof ignoreProblem>[1]) => ignoreProblem(at, problem) }
    } catch {
      return null
    }
  }, [editorRef, engine, api])
  const [menuOpen, setMenuOpen] = useState(false)
  const [exportOpen, setExportOpen] = useState(false)
  const [rangeMode, setRangeMode] = useState(false)
  const [request, setRequest] = useState<{ snap: SheetSnap; n: number } | null>(null)
  const rangeRef = useRef(rangeMode)
  rangeRef.current = rangeMode
  const menuButton = useRef<HTMLButtonElement>(null)
  const menuRef = useRef<HTMLDivElement>(null)

  const cell = useMemo(() => (api ? activeCell(api) : null), [api, version])
  const sheets = useMemo(() => (api ? sheetList(api) : []), [api, version])
  const zoom = useMemo(() => (api ? zoomOf(api) : 1), [api, version])
  const frozen = useMemo(() => (api ? isFrozen(api) : false), [api, version])
  const hasSlicers = useMemo(() => {
    if (!dashboard || !api) return false
    const sheetId = api.getActiveWorkbook()?.getActiveSheet().getSheetId()
    return dashboard.runtime.slicers().some((ref) => ref.sheetId === sheetId)
  }, [dashboard, api, version])

  const say = useCallback((text: string, kind: 'info' | 'error' = 'info') => notify(text, kind), [notify])
  const exec = useCallback((name: CommandName, params?: object) => {
    if (api) void run(api, name, params, say)
  }, [api, say])

  const openEditor = useCallback(() => {
    if (!api) return
    const current = activeCell(api)
    if (!current) return
    setOverlay({ kind: 'editor', ref: current.ref, sheetName: current.sheetName, value: current.value, formula: current.formula })
  }, [api])

  // Touch on the grid: scroll, pinch, tap to select, double tap to edit, long press for actions.
  useEffect(() => {
    if (!api || !grid) return
    return installGestures({
      container: grid,
      api,
      rangeMode: () => rangeRef.current,
      onDoubleTap: openEditor,
      onLongPress: () => setOverlay({ kind: 'cell-actions' }),
      reduceMotion,
    })
  }, [api, grid, openEditor])

  // The grid's hidden typing target must not bring up the on-screen keyboard on every tap.
  useEffect(() => {
    if (!api || !grid) return
    const target = () => document.getElementById('__editor___INTERNAL_EDITOR__DOCS_NORMAL')
    const editor = target()
    const before = editor?.getAttribute('inputmode') ?? null
    editor?.setAttribute('inputmode', 'none')
    return () => {
      const now = target()
      if (!now) return
      if (before === null) now.removeAttribute('inputmode')
      else now.setAttribute('inputmode', before)
    }
  }, [api, grid])

  // Comfortable zoom for fingers: each sheet still at 100 % starts at the phone zoom; put back on leaving.
  const zoomed = useRef(new Map<string, number>())
  // Set once the first sheet is at its phone zoom (tests wait for it before tapping cells).
  const [ready, setReady] = useState(false)
  useEffect(() => {
    if (!api) return
    const target = settings.phoneZoom / 100
    const timers = new Set<ReturnType<typeof setTimeout>>()
    // The sheet's renderer may not be up yet (a workbook just created): try again for a moment.
    const apply = (attempt = 0) => {
      const workbook = api.getActiveWorkbook()
      const sheet = workbook?.getActiveSheet()
      if (!workbook || !sheet) return
      const key = `${workbook.getId()}:${sheet.getSheetId()}`
      if (zoomed.current.has(key)) return
      if (Math.abs(zoomOf(api) - 1) > 0.001) {
        zoomed.current.set(key, zoomOf(api))
        setReady(true)
        return
      }
      if (target !== 1) setZoom(api, target)
      if (Math.abs(zoomOf(api) - target) < 0.001) {
        zoomed.current.set(key, target)
        setReady(true)
      } else if (attempt < 20) {
        const timer = setTimeout(() => {
          timers.delete(timer)
          apply(attempt + 1)
        }, 150)
        timers.add(timer)
      }
    }
    apply()
    const later = () => {
      const timer = setTimeout(() => {
        timers.delete(timer)
        apply()
      }, 0)
      timers.add(timer)
    }
    const sub = api.addEvent(api.Event.ActiveSheetChanged, later)
    const created = api.addEvent(api.Event.WorkbookCreated, later)
    return () => {
      sub.dispose()
      created.dispose()
      timers.forEach(clearTimeout)
    }
  }, [api, settings.phoneZoom])
  useEffect(() => () => {
    // Leaving the phone layout: sheets still at the zoom it set go back to 100 %.
    if (!api) return
    const workbook = api.getActiveWorkbook()
    const sheet = workbook?.getActiveSheet()
    if (!workbook || !sheet) return
    const set = zoomed.current.get(`${workbook.getId()}:${sheet.getSheetId()}`)
    if (set !== undefined && Math.abs(zoomOf(api) - set) < 0.001) setZoom(api, 1)
  }, [api])

  // Dashboard mode at phone width: each dashboard sheet is zoomed to fit the screen's width when
  // shown, and put back to the zoom it had when the mode ends.
  const activeSheetId = useMemo(() => api?.getActiveWorkbook()?.getActiveSheet().getSheetId() ?? '', [api, version])
  const fitted = useRef(new Map<string, number>())
  useEffect(() => {
    if (!api || !engine || !dashboardOn || !grid) return
    const timer = setTimeout(() => {
      const width = dashboardWidth(engine)
      if (!width) return
      const fit = Math.floor(Math.min(1, Math.max(0.5, (grid.clientWidth - 8) / width)) * 20) / 20
      if (!fitted.current.has(activeSheetId)) fitted.current.set(activeSheetId, zoomOf(api))
      if (Math.abs(zoomOf(api) - fit) > 0.001) setZoom(api, fit)
    }, 50)
    return () => clearTimeout(timer)
  }, [api, engine, dashboardOn, grid, activeSheetId])
  useEffect(() => {
    if (dashboardOn || !api || !fitted.current.size) return
    const workbook = api.getActiveWorkbook()
    for (const [sheetId, zoom] of fitted.current) {
      try {
        ;(workbook?.getSheetBySheetId(sheetId) as unknown as { zoom?(ratio: number): unknown } | null)?.zoom?.(zoom)
      } catch {
        // The sheet is gone.
      }
    }
    fitted.current.clear()
  }, [api, dashboardOn])

  // The ⋯ menu: Esc or a press outside closes it, focus goes back to its button.
  useEffect(() => {
    if (!menuOpen) return
    menuRef.current?.querySelector<HTMLElement>('[role=menuitem]')?.focus()
    const onDown = (event: PointerEvent) => {
      if (menuRef.current?.contains(event.target as Node) || menuButton.current?.contains(event.target as Node)) return
      setMenuOpen(false)
    }
    window.addEventListener('pointerdown', onDown, true)
    return () => window.removeEventListener('pointerdown', onDown, true)
  }, [menuOpen])
  const closeMenu = (refocus = true) => {
    setMenuOpen(false)
    setExportOpen(false)
    if (refocus) menuButton.current?.focus()
  }
  const menuItem = (label: string, run: () => void, extra?: Partial<{ 'aria-haspopup': 'menu'; 'aria-expanded': boolean }>) => (
    <button type="button" role="menuitem" className="ph-menu__item" {...extra} onClick={run}>{label}</button>
  )

  const editTools = (
    <div className="ph-tools">
      <Tool icon={<PhIcon.Edit />} label="Edit cell" onClick={openEditor} disabled={dashboardOn && !cell} />
      <Tool icon={<PhIcon.Bold />} label="Bold" onClick={() => exec('bold')} />
      <Tool icon={<PhIcon.Italic />} label="Italic" onClick={() => exec('italic')} />
      <Tool icon={<PhIcon.Fill />} label="Fill" onClick={() => setOverlay({ kind: 'fills' })} />
      <Tool icon={<PhIcon.Format />} label="Number format" onClick={() => setOverlay({ kind: 'formats' })} />
      <Tool icon={<PhIcon.Clear />} label="Clear" onClick={() => exec('clear')} />
      <Tool icon={<PhIcon.Range />} label="Select range" pressed={rangeMode} onClick={() => setRangeMode((on) => !on)} />
    </div>
  )
  const dataTools = (
    <div className="ph-tools">
      <Tool icon={<PhIcon.SortAsc />} label="Sort A→Z" onClick={() => exec('sortAsc')} />
      <Tool icon={<PhIcon.SortDesc />} label="Sort Z→A" onClick={() => exec('sortDesc')} />
      <Tool icon={<PhIcon.Filter />} label="Filter" onClick={() => exec('filter')} />
      {hasSlicers && <Tool icon={<PhIcon.Slicer />} label="Slicers" onClick={() => setOverlay({ kind: 'slicers' })} />}
    </div>
  )
  const insertTools = (
    <div className="ph-tools">
      <Tool icon={<PhIcon.RowAbove />} label="Row above" onClick={() => exec('rowAbove')} />
      <Tool icon={<PhIcon.RowBelow />} label="Row below" onClick={() => exec('rowBelow')} />
      <Tool icon={<PhIcon.ColLeft />} label="Column left" onClick={() => exec('colLeft')} />
      <Tool icon={<PhIcon.ColRight />} label="Column right" onClick={() => exec('colRight')} />
      <Tool icon={<PhIcon.DeleteRow />} label="Delete row" onClick={() => exec('deleteRow')} />
      <Tool icon={<PhIcon.DeleteCol />} label="Delete column" onClick={() => exec('deleteCol')} />
      <Tool icon={<PhIcon.Comment />} label="Comment" onClick={() => exec('comment')} />
    </div>
  )
  const zoomTools = (
    <>
      <Tool icon={<PhIcon.ZoomOut />} label="Zoom out" onClick={() => api && setZoom(api, zoom - 0.1)} disabled={zoom <= 0.5} />
      <span className="ph-tools__value" aria-live="polite" aria-label={`Zoom ${Math.round(zoom * 100)} per cent`}>{Math.round(zoom * 100)}%</span>
      <Tool icon={<PhIcon.ZoomIn />} label="Zoom in" onClick={() => api && setZoom(api, zoom + 0.1)} disabled={zoom >= 2} />
    </>
  )
  const viewTools = (
    <div className="ph-tools">
      <Tool icon={<PhIcon.Freeze />} label={frozen ? 'Unfreeze' : 'Freeze panes'} pressed={frozen} onClick={() => api && void toggleFreeze(api, say)} />
      {zoomTools}
      <Tool icon={<PhIcon.Notebook />} label="Notebook" onClick={() => exec('notebook')} />
      {settings.aiButton && <Tool icon={<PhIcon.Assistant />} label="Assistant" onClick={() => exec('assistant')} />}
      <Tool icon={<PhIcon.Data />} label="Data tables" onClick={() => exec('dataPanel')} />
      <Tool icon={<PhIcon.Dashboard />} label={dashboardOn ? 'Exit dashboard' : 'Dashboard mode'} pressed={dashboardOn} onClick={() => exec('dashboard')} />
    </div>
  )
  const dashboardTools = (
    <div className="ph-tools">
      {hasSlicers && <Tool icon={<PhIcon.Slicer />} label="Slicers" onClick={() => setOverlay({ kind: 'slicers' })} />}
      {zoomTools}
      <Tool icon={<PhIcon.Dashboard />} label="Exit dashboard" pressed onClick={() => exec('dashboard')} />
    </div>
  )
  const groups: SheetGroup[] = dashboardOn
    ? [{ id: 'dashboard', label: 'Dashboard', content: dashboardTools }]
    : [
        { id: 'edit', label: 'Edit', content: editTools },
        { id: 'data', label: 'Data', content: dataTools },
        { id: 'insert', label: 'Insert', content: insertTools },
        { id: 'view', label: 'View', content: viewTools },
      ]

  const cellActions = overlay?.kind === 'cell-actions' && (
    <PhoneDialog title={cell ? `Cell ${cell.range}` : 'Cell'} onClose={() => setOverlay(null)}>
      <div className="ph-list" role="group" aria-label="Cell actions">
        {[
          ['Edit', <PhIcon.Edit key="i" />, () => openEditor()],
          ['Cut', <PhIcon.Cut key="i" />, () => exec('cut')],
          ['Copy', <PhIcon.Copy key="i" />, () => exec('copy')],
          ['Paste', <PhIcon.Paste key="i" />, () => exec('paste')],
          ['Clear contents', <PhIcon.Clear key="i" />, () => exec('clear')],
          ['Insert row above', <PhIcon.RowAbove key="i" />, () => exec('rowAbove')],
          ['Insert column left', <PhIcon.ColLeft key="i" />, () => exec('colLeft')],
          ['Delete row', <PhIcon.DeleteRow key="i" />, () => exec('deleteRow')],
          ['Delete column', <PhIcon.DeleteCol key="i" />, () => exec('deleteCol')],
          ['Sort A→Z', <PhIcon.SortAsc key="i" />, () => exec('sortAsc')],
          ['Sort Z→A', <PhIcon.SortDesc key="i" />, () => exec('sortDesc')],
          ['Comment', <PhIcon.Comment key="i" />, () => exec('comment')],
          [rangeMode ? 'Stop selecting a range' : 'Select a range', <PhIcon.Range key="i" />, () => setRangeMode((on) => !on)],
        ].map(([label, icon, act]) => (
          <button key={label as string} type="button" className="ph-list__item" onClick={() => {
            setOverlay(null)
            ;(act as () => void)()
          }}>
            {icon as ReactNode}
            <span>{label as string}</span>
          </button>
        ))}
      </div>
    </PhoneDialog>
  )

  const sheetPicker = overlay?.kind === 'sheets' && (
    <PhoneDialog title="Sheets" onClose={() => setOverlay(null)}>
      <ul className="ph-list" aria-label="Sheets">
        {sheets.map((sheet) => (
          <li key={sheet.id}>
            <button type="button" className={`ph-list__item${sheet.active ? ' is-on' : ''}`} aria-current={sheet.active ? 'true' : undefined} onClick={() => {
              if (api) activateSheet(api, sheet.id)
              setOverlay(null)
            }}>
              <span>{sheet.name}</span>
            </button>
          </li>
        ))}
      </ul>
    </PhoneDialog>
  )

  const formats = overlay?.kind === 'formats' && (
    <PhoneDialog title="Number format" onClose={() => setOverlay(null)}>
      <div className="ph-list" role="group" aria-label="Number formats">
        {NUMBER_FORMATS.map((format) => (
          <button key={format.name} type="button" className="ph-list__item" onClick={() => {
            if (api) setNumberFormat(api, format.pattern, say)
            setOverlay(null)
          }}>
            <span>{format.name}</span>
            <span className="ph-list__hint">{format.pattern === 'General' ? '' : format.pattern}</span>
          </button>
        ))}
      </div>
    </PhoneDialog>
  )

  const fills = overlay?.kind === 'fills' && (
    <PhoneDialog title="Fill colour" onClose={() => setOverlay(null)}>
      <div className="ph-swatches" role="group" aria-label="Fill colours">
        {FILLS.map((fill) => (
          <button key={fill.name} type="button" className="ph-swatch" aria-label={fill.name} title={fill.name} onClick={() => {
            if (api) void setFill(api, fill.color, say)
            setOverlay(null)
          }}>
            <span className={`ph-swatch__chip${fill.color ? '' : ' ph-swatch__chip--none'}`} style={fill.color ? { background: fill.color } : undefined} aria-hidden="true" />
            <span className="ph-swatch__name">{fill.name}</span>
          </button>
        ))}
      </div>
    </PhoneDialog>
  )

  const slicers = overlay?.kind === 'slicers' && dashboard && api && (
    <PhoneDialog title="Slicers" onClose={() => setOverlay(null)} full>
      <SlicerPanel controller={dashboard} sheetId={api.getActiveWorkbook()?.getActiveSheet().getSheetId() ?? ''} />
    </PhoneDialog>
  )

  const editor = overlay?.kind === 'editor' && api && (
    <EditorSheet
      lint={editorLint ?? undefined}
      cellRef={overlay.ref}
      sheetName={sheets.length > 1 ? overlay.sheetName : ''}
      cell={{ value: overlay.value, formula: overlay.formula }}
      onCancel={() => setOverlay(null)}
      onDone={(result) => {
        const ref = overlay.ref
        setOverlay(null)
        void writeCell(api, ref, result, say)
      }}
    />
  )

  const bottomParts = (
    <>
      {status && <div className={`ph-status${status.kind === 'error' ? ' ph-status--error' : ''}`} role="status">{status.text}</div>}
      {!dashboardOn || dashboard?.mode.state.showTabs ? (
        <nav className="ph-tabs" aria-label="Sheets">
          <button type="button" className="ph-button ph-button--icon" aria-label="All sheets" title="All sheets" aria-haspopup="dialog" onClick={() => setOverlay({ kind: 'sheets' })}><PhIcon.Sheets /></button>
          <div className="ph-tabs__strip">
            {sheets.filter((sheet) => !dashboardOn || dashboard?.mode.state.sheets.includes(sheet.id)).map((sheet) => (
              <button key={sheet.id} type="button" className={`ph-tabs__tab${sheet.active ? ' is-on' : ''}`} aria-current={sheet.active ? 'page' : undefined} ref={sheet.active ? (el) => el?.scrollIntoView?.({ block: 'nearest', inline: 'nearest' }) : undefined} onClick={() => api && activateSheet(api, sheet.id)}>
                {sheet.name}
              </button>
            ))}
          </div>
        </nav>
      ) : null}
      <BottomSheet groups={groups} request={request} />
      {cellActions}
      {sheetPicker}
      {formats}
      {fills}
      {slicers}
      {editor}
    </>
  )

  return (
    <>
      <header className="ph-top" data-phone-shell="" data-ready={ready ? 'true' : undefined}>
        <div className="ph-top__row">
          <div className="ph-top__doc">
            <span className="ph-top__name" title={name}>{name}</span>
            {dirty && <span className="ph-top__dirty" role="img" aria-label="Unsaved changes" />}
          </div>
          {dashboardOn && <button type="button" className="ph-button" onClick={() => exec('dashboard')}>Exit</button>}
          <button type="button" className="ph-button ph-button--icon" aria-label="Undo" title="Undo" onClick={() => exec('undo')}><PhIcon.Undo /></button>
          <button type="button" className="ph-button ph-button--icon" aria-label="Redo" title="Redo" onClick={() => exec('redo')}><PhIcon.Redo /></button>
          <button type="button" className="ph-button ph-button--icon" aria-label="Search" title="Search" onClick={() => exec('find')}><PhIcon.Search /></button>
          <div className="ph-menu">
            <button ref={menuButton} type="button" className="ph-button ph-button--icon" aria-label="More" title="More" aria-haspopup="menu" aria-expanded={menuOpen} onClick={() => (menuOpen ? closeMenu() : setMenuOpen(true))}><PhIcon.More /></button>
            {menuOpen && (
              <div
                ref={menuRef}
                className="ph-menu__popup"
                role="menu"
                aria-label="File"
                onKeyDown={(event) => {
                  if (event.key === 'Escape') {
                    event.preventDefault()
                    event.stopPropagation()
                    closeMenu()
                    return
                  }
                  if (event.key !== 'ArrowDown' && event.key !== 'ArrowUp') return
                  event.preventDefault()
                  const items = [...(menuRef.current?.querySelectorAll<HTMLElement>('[role=menuitem]') ?? [])]
                  const i = items.indexOf(document.activeElement as HTMLElement)
                  items[(i + (event.key === 'ArrowDown' ? 1 : items.length - 1)) % items.length]?.focus()
                }}
              >
                {actions.home && menuItem('Home', () => { closeMenu(false); actions.home?.() })}
                {menuItem('New', () => { closeMenu(false); actions.newWorkbook() })}
                {menuItem('New from Template…', () => { closeMenu(false); actions.newFromTemplate() })}
                {menuItem('Open…', () => { closeMenu(false); actions.open() })}
                {menuItem('Save', () => { closeMenu(false); actions.save() })}
                {menuItem('Save As…', () => { closeMenu(false); actions.saveAs() })}
                {menuItem('Share…', () => { closeMenu(false); actions.share() })}
                {menuItem('Version History', () => { closeMenu(false); actions.versions() })}
                {menuItem('Export', () => setExportOpen((open) => !open), { 'aria-haspopup': 'menu', 'aria-expanded': exportOpen })}
                {exportOpen && (
                  <div className="ph-menu__sub" role="group" aria-label="Export">
                    {MENU_EXPORTS.map((choice) => (
                      <button key={choice.format} type="button" role="menuitem" className="ph-menu__item ph-menu__item--sub" onClick={() => { closeMenu(false); actions.exportAs(choice.format) }}>{choice.label}</button>
                    ))}
                  </div>
                )}
                {menuItem('All commands…', () => { closeMenu(false); actions.commands() })}
                {menuItem('Customise', () => { closeMenu(false); actions.customise() })}
                {menuItem('Report a problem', () => { closeMenu(false); actions.report() })}
              </div>
            )}
          </div>
        </div>
        {!dashboardOn && (
          <div className="ph-cell">
            <span className="ph-cell__ref" aria-label="Active cell">{cell ? cell.range : ''}</span>
            <span className="ph-cell__value" title={cell?.formula || cell?.display}>{cell ? cell.formula || cell.display : ''}</span>
            {rangeMode && <button type="button" className="ph-chip" onClick={() => setRangeMode(false)}>Range: tap to extend · Done</button>}
            <button type="button" className="ph-button" onClick={openEditor} disabled={!cell}><PhIcon.Edit /> Edit</button>
          </div>
        )}
      </header>
      {bottom ? createPortal(bottomParts, bottom) : null}
    </>
  )
}

/** Width (sheet px at 100 %) of the dashboard on the active sheet: its objects and used columns. */
function dashboardWidth(engine: SpreadsheetEngine): number {
  const api = engine.univerAPI
  const workbook = api.getActiveWorkbook()
  const sheet = workbook?.getActiveSheet()
  if (!workbook || !sheet) return 0
  let right = 0
  try {
    const drawings = engine.univer.__getInjector().get(ISheetDrawingService)
    for (const drawing of Object.values(drawings.getDrawingData(workbook.getId(), sheet.getSheetId()) ?? {})) {
      const t = (drawing as { transform?: { left?: number; width?: number } }).transform
      if (t) right = Math.max(right, (t.left ?? 0) + (t.width ?? 0))
    }
  } catch {
    // No drawings service.
  }
  try {
    const last = sheet.getLastColumn()
    let x = 0
    for (let c = 0; c <= last && c < 200; c++) x += sheet.getColumnWidth(c)
    right = Math.max(right, x)
  } catch {
    // Empty sheet.
  }
  return right
}
