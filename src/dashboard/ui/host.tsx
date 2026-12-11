/**
 * The dashboard UI beside the grid: the floating bar in dashboard mode (sheet
 * tabs and the exit button), short notices, and the dialogs (insert slicers,
 * Report Connections, slicer settings, dashboard settings, share).
 */
import { useState, useSyncExternalStore } from 'react'
import { createRoot } from 'react-dom/client'
import type { SlicerStyle } from '../../data/pivot/slicers'
import { Dialog } from '../../workbook/ui/common'
import type { DashboardController } from '../controller'

type Props = { controller: DashboardController }

function useVersion(controller: DashboardController): number {
  return useSyncExternalStore(controller.subscribe, controller.getVersion)
}

function Bar({ controller }: Props) {
  const { state } = controller.mode
  if (!state.active) return null
  const fWorkbook = controller.api.getActiveWorkbook()
  const active = fWorkbook?.getActiveSheet().getSheetId()
  return (
    <div className="dsh-bar" role="toolbar" aria-label="Dashboard">
      {state.showTabs && state.sheets.map((sheetId) => (
        <button key={sheetId} type="button" className={`dsh-bar__tab${sheetId === active ? ' is-on' : ''}`} aria-pressed={sheetId === active} onClick={() => controller.mode.show(sheetId)}>
          {fWorkbook?.getSheetBySheetId(sheetId)?.getSheetName() ?? sheetId}
        </button>
      ))}
      <button type="button" className="dsh-bar__exit" title="Leave dashboard mode (Esc)" onClick={() => controller.exitMode()}>Exit dashboard</button>
    </div>
  )
}

function InsertDialog({ controller }: Props) {
  const dialog = controller.dialog
  const [chosen, setChosen] = useState<string[]>([])
  if (dialog?.kind !== 'insert') return null
  const columns = dialog.slicerKind === 'timeline' ? dialog.dateColumns : dialog.data.headers
  const label = dialog.slicerKind === 'timeline' ? 'Insert Timelines' : 'Insert Slicers'
  const toggle = (column: string, on: boolean) => setChosen((list) => (on ? [...list, column] : list.filter((c) => c !== column)))
  const ok = () => {
    controller.close()
    controller.insertSlicers(columns.filter((c) => chosen.includes(c)), dialog.slicerKind, dialog.source)
  }
  return (
    <Dialog
      title={label}
      onClose={() => controller.close()}
      footer={<><button type="button" onClick={() => controller.close()}>Cancel</button><button type="button" className="wb-primary" disabled={!chosen.length} onClick={ok}>OK</button></>}
    >
      <p className="wb-muted">{dialog.slicerKind === 'timeline' ? 'Pick the date columns to filter by.' : 'Pick the columns to make slicers for.'}</p>
      <div className="dsh-checks">
        {columns.map((column) => (
          <label key={column} className="wb-row">
            <input type="checkbox" checked={chosen.includes(column)} onChange={(event) => toggle(column, event.target.checked)} />
            {column}
          </label>
        ))}
      </div>
    </Dialog>
  )
}

function ConnectionsDialog({ controller }: Props) {
  const dialog = controller.dialog
  const slicerId = dialog?.kind === 'connections' ? dialog.slicerId : ''
  const candidates = controller.runtime.candidates(slicerId)
  const [chosen, setChosen] = useState<Set<string>>(() => new Set(candidates.filter((c) => c.connected).map((c) => c.key)))
  if (dialog?.kind !== 'connections') return null
  const ref = controller.runtime.slicer(slicerId)
  const toggle = (key: string, on: boolean) => setChosen((set) => {
    const next = new Set(set)
    if (on) next.add(key)
    else next.delete(key)
    return next
  })
  const ok = () => {
    controller.runtime.setConnections(slicerId, [...chosen])
    controller.close()
  }
  return (
    <Dialog
      title={`Report Connections (${ref?.stored.title || ref?.stored.column || 'Slicer'})`}
      onClose={() => controller.close()}
      footer={<><button type="button" onClick={() => controller.close()}>Cancel</button><button type="button" className="wb-primary" onClick={ok}>OK</button></>}
    >
      <p className="wb-muted">What this slicer filters. Anything with a "{ref?.stored.column}" column can be connected, on any sheet.</p>
      {candidates.length ? (
        <table className="dsh-table">
          <thead><tr><th /><th>Name</th><th>Sheet</th></tr></thead>
          <tbody>
            {candidates.map((c) => (
              <tr key={c.key}>
                <td><input type="checkbox" aria-label={c.label} checked={chosen.has(c.key)} onChange={(event) => toggle(c.key, event.target.checked)} /></td>
                <td>{c.label}</td>
                <td>{c.sheetName || '—'}</td>
              </tr>
            ))}
          </tbody>
        </table>
      ) : <p>Nothing in this workbook has that column.</p>}
    </Dialog>
  )
}

const STYLES: Array<[SlicerStyle, string]> = [['blue', 'Blue'], ['green', 'Green'], ['orange', 'Orange'], ['purple', 'Purple'], ['gray', 'Gray']]

function SlicerSettingsDialog({ controller }: Props) {
  const dialog = controller.dialog
  const slicerId = dialog?.kind === 'slicerSettings' ? dialog.slicerId : ''
  const ref = controller.runtime.slicer(slicerId)
  const [title, setTitle] = useState(ref?.stored.title ?? '')
  const [look, setLook] = useState(ref?.stored.look ?? {})
  if (dialog?.kind !== 'slicerSettings' || !ref) return null
  const ok = () => {
    controller.runtime.update(slicerId, { title: title.trim() || undefined, look })
    controller.close()
  }
  return (
    <Dialog
      title="Slicer Settings"
      onClose={() => controller.close()}
      footer={<><button type="button" onClick={() => controller.close()}>Cancel</button><button type="button" className="wb-primary" onClick={ok}>OK</button></>}
    >
      <label className="wb-field">Caption<input type="text" value={title} placeholder={ref.stored.column} onChange={(event) => setTitle(event.target.value)} /></label>
      <div className="wb-field">
        <span>Style</span>
        <div className="dsh-styles" role="radiogroup" aria-label="Style">
          {STYLES.map(([style, label]) => (
            <button key={style} type="button" role="radio" aria-checked={(look.style ?? 'blue') === style} className={`dsh-style dsl--${style}${(look.style ?? 'blue') === style ? ' is-on' : ''}`} onClick={() => setLook({ ...look, style })}>
              <span className="dsl__item is-on">{label}</span>
            </button>
          ))}
        </div>
      </div>
      {ref.stored.kind === 'list' && (
        <>
          <div className="wb-row">
            <label className="wb-field">Columns<input type="number" min={1} max={6} value={look.columns ?? 1} onChange={(event) => setLook({ ...look, columns: Math.max(1, Math.min(6, Number(event.target.value) || 1)) })} /></label>
            <label className="wb-field">Button height<input type="number" min={16} max={64} value={look.itemHeight ?? 26} onChange={(event) => setLook({ ...look, itemHeight: Math.max(16, Math.min(64, Number(event.target.value) || 26)) })} /></label>
          </div>
          <label className="wb-field">Sort items<select value={look.sort ?? 'asc'} onChange={(event) => setLook({ ...look, sort: event.target.value as 'asc' | 'desc' })}><option value="asc">Ascending (A to Z)</option><option value="desc">Descending (Z to A)</option></select></label>
          <label className="wb-row"><input type="checkbox" checked={look.hideEmpty === true} onChange={(event) => setLook({ ...look, hideEmpty: event.target.checked })} />Hide items with no data</label>
        </>
      )}
      <label className="wb-row"><input type="checkbox" checked={look.showHeader !== false} onChange={(event) => setLook({ ...look, showHeader: event.target.checked })} />Display header</label>
      <p className="wb-muted">Drag the slicer's edges to resize it.</p>
    </Dialog>
  )
}

function SettingsDialog({ controller }: Props) {
  const current = controller.settings()
  const [settings, setSettings] = useState(current)
  if (controller.dialog?.kind !== 'settings') return null
  const fWorkbook = controller.api.getActiveWorkbook()
  const sheets = fWorkbook?.getSheets() ?? []
  const inputs = Object.entries(settings.inputCells).reduce((n, [, ranges]) => n + ranges.length, 0)
  const ok = () => {
    controller.setSettings(settings)
    controller.close()
  }
  return (
    <Dialog
      title="Dashboard Settings"
      onClose={() => controller.close()}
      footer={<><button type="button" onClick={() => controller.close()}>Cancel</button><button type="button" className="wb-primary" onClick={ok}>OK</button></>}
    >
      <div className="wb-section-title">Dashboard sheets</div>
      <p className="wb-muted">Shown in dashboard mode; none ticked means the sheet you are on.</p>
      <div className="dsh-checks">
        {sheets.map((sheet) => {
          const id = sheet.getSheetId()
          return (
            <label key={id} className="wb-row">
              <input type="checkbox" checked={settings.sheets.includes(id)} onChange={(event) => setSettings({ ...settings, sheets: event.target.checked ? sheets.map((s) => s.getSheetId()).filter((s) => s === id || settings.sheets.includes(s)) : settings.sheets.filter((s) => s !== id) })} />
              {sheet.getSheetName()}
            </label>
          )
        })}
      </div>
      <label className="wb-row"><input type="checkbox" checked={settings.showTabs} onChange={(event) => setSettings({ ...settings, showTabs: event.target.checked })} />Show tabs for the dashboard sheets</label>
      <label className="wb-row"><input type="checkbox" checked={settings.openInDashboard} onChange={(event) => setSettings({ ...settings, openInDashboard: event.target.checked })} />Open this workbook in dashboard mode</label>
      <label className="wb-field">Snap grid (pixels)<input type="number" min={2} max={100} value={settings.grid} onChange={(event) => setSettings({ ...settings, grid: Math.max(2, Math.min(100, Number(event.target.value) || 8)) })} /></label>
      <div className="wb-section-title">Input cells</div>
      <div className="wb-row">
        <span className="wb-muted">{inputs ? `${inputs} range${inputs === 1 ? '' : 's'} stay editable in dashboard mode.` : 'No input cells: the whole dashboard is read-only.'}</span>
        {inputs > 0 && <button type="button" onClick={() => setSettings({ ...settings, inputCells: {} })}>Clear all</button>}
      </div>
      <p className="wb-muted">Mark cells with View › Mark Input Cells.</p>
    </Dialog>
  )
}

function ShareDialog({ controller }: Props) {
  const dialog = controller.dialog
  const [copied, setCopied] = useState(false)
  if (dialog?.kind !== 'share') return null
  const sheetName = controller.api.getActiveWorkbook()?.getSheetBySheetId(dialog.sheetId)?.getSheetName() ?? ''
  return (
    <Dialog title="Share Dashboard" onClose={() => controller.close()} footer={<button type="button" className="wb-primary" onClick={() => controller.close()}>Done</button>}>
      {dialog.busy && <p>Creating a view link…</p>}
      {dialog.error && <p className="wb-error">{dialog.error}</p>}
      {dialog.url && (
        <>
          <p>Anyone with this link can open <strong>{sheetName}</strong> as a dashboard. They can use the slicers (their choices stay in their own tab) but cannot edit the workbook.</p>
          <div className="wb-row">
            <input type="text" readOnly value={dialog.url} aria-label="Dashboard link" onFocus={(event) => event.target.select()} style={{ flex: 1 }} />
            <button type="button" onClick={() => void navigator.clipboard?.writeText(dialog.url!).then(() => setCopied(true))}>{copied ? 'Copied' : 'Copy'}</button>
          </div>
          <p className="wb-muted">Manage or revoke links under Share… in the top bar.</p>
        </>
      )}
    </Dialog>
  )
}

function Host({ controller }: Props) {
  const version = useVersion(controller)
  const dialog = controller.dialog
  const key = `${dialog?.kind ?? 'none'}-${dialog && 'slicerId' in dialog ? dialog.slicerId : ''}`
  return (
    <>
      <Bar controller={controller} />
      {controller.notice && <div className={`dsh-notice dsh-notice--${controller.notice.kind}`} role="status">{controller.notice.text}</div>}
      {dialog?.kind === 'insert' && <InsertDialog key={key} controller={controller} />}
      {dialog?.kind === 'connections' && <ConnectionsDialog key={key} controller={controller} />}
      {dialog?.kind === 'slicerSettings' && <SlicerSettingsDialog key={key} controller={controller} />}
      {dialog?.kind === 'settings' && <SettingsDialog key={key} controller={controller} />}
      {dialog?.kind === 'share' && <ShareDialog key={`${key}-${version > 0}`} controller={controller} />}
    </>
  )
}

export function mountDashboardHost(controller: DashboardController): () => void {
  const element = document.createElement('div')
  element.className = 'dsh-host'
  document.body.appendChild(element)
  const root = createRoot(element)
  root.render(<Host controller={controller} />)
  return () => {
    queueMicrotask(() => root.unmount())
    element.remove()
  }
}
