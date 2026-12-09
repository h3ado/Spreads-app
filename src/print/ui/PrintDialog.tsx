/**
 * Print Preview and Page Setup in one dialog, as in Excel's Print screen:
 * the page preview with navigation and thumbnails on the right, the settings
 * of the active sheet on the left in four tabs (Page, Margins, Header/Footer,
 * Sheet), and Print / Export PDF.
 *
 * Every change is applied at once as one undoable mutation (typed values when
 * the field is left or Enter is pressed), so the preview always shows what
 * will print and Ctrl+Z works after the dialog is closed.
 */
import { useCallback, useEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import type { PageSetupTab, PrintScope } from '../current'
import { HF_CODES, HF_PRESETS, joinSections, parseHeaderFooter, plainText, splitSections } from '../headerfooter'
import { PAGE_CSS, renderPageHtml } from '../html'
import {
  areaRef, DEFAULT_MARGINS, MARGIN_PRESETS, marginsOf, PAPER_SIZES, paperOf, parseAreaList, parseTitleColumns, parseTitleRows,
  type PrintSettings,
} from '../model'
import type { PageLayout } from '../layout'
import type { PrintController } from '../runtime'
import './print.css'

const THUMBNAIL_LIMIT = 60
const PX_PER_PT = 96 / 72

interface Props {
  controller: PrintController
  mode: 'print' | 'pdf'
  initialTab: PageSetupTab
  onClose(): void
}

/** A text field that applies its value when left or on Enter (one undo step per edit, not per key). */
function CommitField({ value, onCommit, label, width, invalid, placeholder }: {
  value: string
  onCommit(text: string): boolean | void
  label: string
  width?: number
  invalid?: boolean
  placeholder?: string
}) {
  const [text, setText] = useState(value)
  const [error, setError] = useState(false)
  useEffect(() => {
    setText(value)
    setError(false)
  }, [value])
  const commit = () => {
    if (text === value) return
    const ok = onCommit(text)
    setError(ok === false)
  }
  return (
    <input
      className={`pr-input${error || invalid ? ' pr-input--error' : ''}`}
      aria-label={label}
      value={text}
      placeholder={placeholder}
      style={width ? { width } : undefined}
      onChange={(event) => setText(event.target.value)}
      onBlur={commit}
      onKeyDown={(event) => {
        if (event.key === 'Enter') {
          event.preventDefault()
          commit()
        }
      }}
    />
  )
}

function NumberField({ value, onCommit, label, min, max, step, width }: { value: number; onCommit(n: number): void; label: string; min: number; max: number; step?: number; width?: number }) {
  return (
    <CommitField
      label={label}
      width={width ?? 64}
      value={String(Math.round(value * 100) / 100)}
      onCommit={(text) => {
        const n = Number(text)
        if (!Number.isFinite(n) || n < min || n > max) return false
        onCommit(step ? Math.round(n / step) * step : n)
        return true
      }}
    />
  )
}

export function PrintDialog({ controller, mode, initialTab, onClose }: Props) {
  const api = controller.api
  const unitId = api.getActiveWorkbook()?.getId() ?? ''
  const sheetId = api.getActiveWorkbook()?.getActiveSheet()?.getSheetId() ?? ''
  const sheetName = api.getActiveWorkbook()?.getActiveSheet()?.getSheetName() ?? ''
  const store = controller.store
  const version = useSyncExternalStore(
    useCallback((listener: () => void) => store.subscribe(listener), [store]),
    () => JSON.stringify(store.settings(unitId, sheetId)),
  )
  const settings: PrintSettings = useMemo(() => JSON.parse(version) as PrintSettings, [version])
  const [tab, setTab] = useState<PageSetupTab>(initialTab)
  const [scope, setScope] = useState<PrintScope>('sheet')
  const [pageIndex, setPageIndex] = useState(0)
  const [busy, setBusy] = useState<string | null>(null)
  const [message, setMessage] = useState<string | null>(null)
  const [hasSelection] = useState(() => controller.selection().some((r) => r.endRow > r.startRow || r.endColumn > r.startColumn))

  const change = useCallback((patch: Partial<PrintSettings> | ((current: PrintSettings) => PrintSettings)) => {
    store.update(unitId, sheetId, patch)
  }, [store, unitId, sheetId])

  // The job is rebuilt whenever the settings change; laying out is cheap next to reading cells.
  const job = useMemo(() => controller.job(scope), [controller, scope, version]) // eslint-disable-line react-hooks/exhaustive-deps
  const layouts = useMemo(() => controller.layoutJob(job, (_sheet, i) => i < THUMBNAIL_LIMIT * 4), [controller, job])
  const total = job.pageCount
  const current = Math.min(pageIndex, Math.max(0, layouts.length - 1))
  useEffect(() => {
    if (pageIndex > Math.max(0, layouts.length - 1)) setPageIndex(Math.max(0, layouts.length - 1))
  }, [layouts.length, pageIndex])
  const percent = job.sheets.find((sheet) => sheet.sheetId === sheetId)?.pagination.percent ?? 100

  // Preview scaled to the space it has.
  const stageRef = useRef<HTMLDivElement>(null)
  const [stage, setStage] = useState({ width: 600, height: 700 })
  useEffect(() => {
    const element = stageRef.current
    if (!element) return
    const observer = new ResizeObserver(() => setStage({ width: element.clientWidth, height: element.clientHeight }))
    observer.observe(element)
    setStage({ width: element.clientWidth, height: element.clientHeight })
    return () => observer.disconnect()
  }, [])
  const layout = layouts[current]
  const zoom = layout ? Math.min((stage.width - 32) / (layout.width * PX_PER_PT), (stage.height - 32) / (layout.height * PX_PER_PT)) : 1
  const pageHtml = useMemo(() => (layout ? renderPageHtml(layout) : ''), [layout])

  useEffect(() => {
    const onKey = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.stopPropagation()
        onClose()
      } else if ((event.key === 'PageDown' || (event.key === 'ArrowRight' && event.altKey))) {
        setPageIndex((i) => Math.min(i + 1, layouts.length - 1))
      } else if ((event.key === 'PageUp' || (event.key === 'ArrowLeft' && event.altKey))) {
        setPageIndex((i) => Math.max(i - 1, 0))
      }
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [layouts.length, onClose])

  const run = async (what: 'print' | 'pdf') => {
    setBusy(what === 'print' ? 'Preparing pages…' : 'Writing PDF…')
    setMessage(null)
    try {
      if (what === 'print') {
        await controller.print(scope)
        onClose()
      } else {
        const name = await controller.exportPdf(scope)
        if (name) setMessage(`Saved ${name}`)
      }
    } catch (error) {
      setMessage(`Could not ${what === 'print' ? 'print' : 'export the PDF'}: ${error instanceof Error ? error.message : String(error)}`)
    } finally {
      setBusy(null)
    }
  }

  const margins = marginsOf(settings)
  const paper = paperOf(settings.paperSize)

  return (
    <div className="pr-backdrop" onMouseDown={(event) => event.target === event.currentTarget && onClose()}>
      <div className="pr-dialog" role="dialog" aria-modal="true" aria-label="Print">
        <style>{PAGE_CSS}</style>
        <aside className="pr-settings">
          <header className="pr-header">
            <h2>{mode === 'pdf' ? 'Export PDF' : 'Print'}</h2>
            <span className="pr-sheet" title="Settings apply to this sheet">{sheetName}</span>
          </header>
          <div className="pr-actions">
            <button type="button" className={mode === 'print' ? 'pr-primary' : ''} disabled={!!busy || !total} onClick={() => void run('print')}>Print…</button>
            <button type="button" className={mode === 'pdf' ? 'pr-primary' : ''} disabled={!!busy || !total} onClick={() => void run('pdf')}>Export PDF…</button>
          </div>
          <label className="pr-row">
            <span>Print what</span>
            <select className="pr-select" value={scope} onChange={(event) => { setScope(event.target.value as PrintScope); setPageIndex(0) }}>
              <option value="sheet">Active sheet</option>
              <option value="workbook">Entire workbook</option>
              <option value="selection" disabled={!hasSelection}>Selection</option>
            </select>
          </label>
          {(busy || message) && <div className="pr-status" role="status">{busy ?? message}</div>}
          <nav className="pr-tabs" role="tablist">
            {([['page', 'Page'], ['margins', 'Margins'], ['headerFooter', 'Header/Footer'], ['sheet', 'Sheet']] as const).map(([key, label]) => (
              <button key={key} type="button" role="tab" aria-selected={tab === key} className={tab === key ? 'pr-tab pr-tab--on' : 'pr-tab'} onClick={() => setTab(key)}>{label}</button>
            ))}
          </nav>
          <div className="pr-panel" role="tabpanel">
            {tab === 'page' && (
              <>
                <fieldset className="pr-group">
                  <legend>Orientation</legend>
                  <label><input type="radio" name="pr-orientation" checked={settings.orientation !== 'landscape'} onChange={() => change({ orientation: 'portrait' })} /> Portrait</label>
                  <label><input type="radio" name="pr-orientation" checked={settings.orientation === 'landscape'} onChange={() => change({ orientation: 'landscape' })} /> Landscape</label>
                </fieldset>
                <fieldset className="pr-group">
                  <legend>Scaling</legend>
                  <label className="pr-line">
                    <input type="radio" name="pr-scaling" checked={!settings.fitToPage} onChange={() => change((c) => ({ ...c, fitToPage: false }))} />
                    Adjust to
                    <NumberField label="Scale percent" value={settings.fitToPage ? percent : settings.scale ?? 100} min={10} max={400} step={1} width={56} onCommit={(n) => change((c) => ({ ...c, fitToPage: false, scale: n }))} />
                    % normal size
                  </label>
                  <label className="pr-line">
                    <input type="radio" name="pr-scaling" checked={!!settings.fitToPage} onChange={() => change((c) => ({ ...c, fitToPage: true, fitToWidth: c.fitToWidth ?? 1, fitToHeight: c.fitToHeight ?? 1 }))} />
                    Fit to
                    <NumberField label="Pages wide" value={settings.fitToPage ? settings.fitToWidth ?? 1 : 1} min={0} max={999} step={1} width={44} onCommit={(n) => change((c) => ({ ...c, fitToPage: true, fitToWidth: n, fitToHeight: c.fitToPage ? c.fitToHeight ?? 1 : 1 }))} />
                    wide by
                    <NumberField label="Pages tall" value={settings.fitToPage ? settings.fitToHeight ?? 1 : 1} min={0} max={999} step={1} width={44} onCommit={(n) => change((c) => ({ ...c, fitToPage: true, fitToHeight: n, fitToWidth: c.fitToPage ? c.fitToWidth ?? 1 : 1 }))} />
                    tall
                  </label>
                  <div className="pr-hint">0 means as many pages as needed in that direction. Now printing at {percent}%.</div>
                  <div className="pr-buttons">
                    <button type="button" onClick={() => change((c) => ({ ...c, fitToPage: false, scale: undefined }))}>No scaling</button>
                    <button type="button" onClick={() => change((c) => ({ ...c, fitToPage: true, fitToWidth: 1, fitToHeight: 1 }))}>Fit sheet on one page</button>
                    <button type="button" onClick={() => change((c) => ({ ...c, fitToPage: true, fitToWidth: 1, fitToHeight: 0 }))}>Fit all columns on one page</button>
                    <button type="button" onClick={() => change((c) => ({ ...c, fitToPage: true, fitToWidth: 0, fitToHeight: 1 }))}>Fit all rows on one page</button>
                  </div>
                </fieldset>
                <label className="pr-row">
                  <span>Paper size</span>
                  <select className="pr-select" value={paper.code} onChange={(event) => change({ paperSize: Number(event.target.value) })}>
                    {PAPER_SIZES.map((p) => <option key={p.code} value={p.code}>{p.name} ({Math.round(p.width / 72 * 100) / 100}" × {Math.round(p.height / 72 * 100) / 100}")</option>)}
                  </select>
                </label>
                <label className="pr-row">
                  <span>First page number</span>
                  <CommitField
                    label="First page number"
                    width={80}
                    placeholder="Auto"
                    value={settings.firstPageNumber === undefined ? '' : String(settings.firstPageNumber)}
                    onCommit={(text) => {
                      if (!text.trim() || /^auto$/i.test(text.trim())) {
                        change((c) => ({ ...c, firstPageNumber: undefined }))
                        return true
                      }
                      const n = Number(text)
                      if (!Number.isInteger(n)) return false
                      change({ firstPageNumber: n })
                      return true
                    }}
                  />
                </label>
              </>
            )}
            {tab === 'margins' && (
              <>
                <div className="pr-margins">
                  {(['top', 'header', 'left', 'right', 'bottom', 'footer'] as const).map((key) => (
                    <label key={key} className={`pr-margin pr-margin--${key}`}>
                      <span>{key[0].toUpperCase() + key.slice(1)}</span>
                      <NumberField label={`${key} margin in inches`} value={margins[key]} min={0} max={20} onCommit={(n) => change((c) => ({ ...c, margins: { ...DEFAULT_MARGINS, ...c.margins, [key]: n } }))} />
                    </label>
                  ))}
                </div>
                <div className="pr-hint">Inches.</div>
                <div className="pr-buttons">
                  {Object.entries(MARGIN_PRESETS).map(([key, preset]) => (
                    <button key={key} type="button" onClick={() => change({ margins: preset.margins })}>{preset.label}</button>
                  ))}
                </div>
                <fieldset className="pr-group">
                  <legend>Center on page</legend>
                  <label><input type="checkbox" checked={!!settings.horizontalCentered} onChange={(event) => change({ horizontalCentered: event.target.checked })} /> Horizontally</label>
                  <label><input type="checkbox" checked={!!settings.verticalCentered} onChange={(event) => change({ verticalCentered: event.target.checked })} /> Vertically</label>
                </fieldset>
              </>
            )}
            {tab === 'headerFooter' && <HeaderFooterTab settings={settings} change={change} sheetName={sheetName} file={job.title} />}
            {tab === 'sheet' && <SheetTab settings={settings} change={change} controller={controller} />}
          </div>
        </aside>
        <section className="pr-preview">
          <div className="pr-stage" ref={stageRef}>
            {layout
              ? (
                <div className="pr-paper" style={{ width: layout.width * PX_PER_PT * zoom, height: layout.height * PX_PER_PT * zoom }}>
                  <div style={{ transform: `scale(${zoom})`, transformOrigin: '0 0' }} dangerouslySetInnerHTML={{ __html: pageHtml }} />
                </div>
              )
              : <div className="pr-empty">{busy ?? 'Nothing to print on this sheet. Type something in a cell or set a print area.'}</div>}
          </div>
          <div className="pr-nav">
            <button type="button" aria-label="Previous page" disabled={current <= 0} onClick={() => setPageIndex(current - 1)}>‹</button>
            <span aria-live="polite">{total ? `Page ${current + 1} of ${total}` : 'No pages'}{layout ? ` · ${layout.sheet}` : ''}</span>
            <button type="button" aria-label="Next page" disabled={current >= layouts.length - 1} onClick={() => setPageIndex(current + 1)}>›</button>
          </div>
          <div className="pr-thumbs" role="listbox" aria-label="Pages">
            {layouts.slice(0, THUMBNAIL_LIMIT).map((page, i) => (
              <Thumbnail key={i} index={i} selected={i === current} page={page} onSelect={() => setPageIndex(i)} />
            ))}
            {layouts.length > THUMBNAIL_LIMIT && <span className="pr-more">+{layouts.length - THUMBNAIL_LIMIT} more</span>}
          </div>
        </section>
        <button type="button" className="pr-close" aria-label="Close" onClick={onClose}>×</button>
      </div>
    </div>
  )
}

function Thumbnail({ index, selected, page, onSelect }: { index: number; selected: boolean; page: PageLayout; onSelect(): void }) {
  const { width, height } = page
  const scale = 72 / (height * PX_PER_PT)
  const markup = useMemo(() => renderPageHtml(page), [page])
  return (
    <button type="button" role="option" aria-selected={selected} className={`pr-thumb${selected ? ' pr-thumb--on' : ''}`} title={`Page ${index + 1}`} onClick={onSelect}>
      <span className="pr-thumb__paper" style={{ width: width * PX_PER_PT * scale, height: height * PX_PER_PT * scale }}>
        <span style={{ display: 'block', transform: `scale(${scale})`, transformOrigin: '0 0' }} dangerouslySetInnerHTML={{ __html: markup }} />
      </span>
      <span className="pr-thumb__label">{index + 1}</span>
    </button>
  )
}

type Change = (patch: Partial<PrintSettings> | ((current: PrintSettings) => PrintSettings)) => void

function HeaderFooterTab({ settings, change, sheetName, file }: { settings: PrintSettings; change: Change; sheetName: string; file: string }) {
  const hf = settings.headerFooter ?? {}
  const focused = useRef<{ part: 'oddHeader' | 'oddFooter'; section: 'left' | 'center' | 'right'; input: HTMLInputElement } | null>(null)
  const setCode = (part: 'oddHeader' | 'oddFooter', code: string) => change((c) => ({ ...c, headerFooter: { ...c.headerFooter, [part]: code || undefined } }))
  const sample = { page: 1, pages: 3, date: new Date(), file, sheet: sheetName }
  const presetOf = (code: string | undefined) => HF_PRESETS.find((p) => p.code === (code ?? ''))?.code
  const row = (part: 'oddHeader' | 'oddFooter', label: string) => {
    const sections = splitSections(hf[part])
    const parsed = parseHeaderFooter(hf[part], sample)
    return (
      <fieldset className="pr-group">
        <legend>{label}</legend>
        <select className="pr-select" aria-label={`${label} preset`} value={presetOf(hf[part]) ?? '__custom'} onChange={(event) => event.target.value !== '__custom' && setCode(part, event.target.value)}>
          {HF_PRESETS.map((p) => <option key={p.label} value={p.code}>{p.code ? plainText([...parseHeaderFooter(p.code, sample).left, { text: ' ' }, ...parseHeaderFooter(p.code, sample).center, { text: ' ' }, ...parseHeaderFooter(p.code, sample).right]).trim() : p.label}</option>)}
          {presetOf(hf[part]) === undefined && <option value="__custom">(custom)</option>}
        </select>
        <div className="pr-sections">
          {(['left', 'center', 'right'] as const).map((section) => (
            <label key={section}>
              <span>{section[0].toUpperCase() + section.slice(1)}</span>
              <SectionInput
                value={sections[section]}
                label={`${label} ${section} section`}
                onFocus={(input) => { focused.current = { part, section, input } }}
                onCommit={(text) => setCode(part, joinSections(section === 'left' ? text : sections.left, section === 'center' ? text : sections.center, section === 'right' ? text : sections.right))}
              />
            </label>
          ))}
        </div>
        <div className="pr-hfpreview" aria-label={`${label} preview`}>
          <span>{plainText(parsed.left)}</span><span>{plainText(parsed.center)}</span><span>{plainText(parsed.right)}</span>
        </div>
      </fieldset>
    )
  }
  return (
    <>
      <div className="pr-codes" aria-label="Insert a field">
        {HF_CODES.map((code) => (
          <button
            key={code.code}
            type="button"
            title={code.title}
            onMouseDown={(event) => event.preventDefault()}
            onClick={() => {
              const target = focused.current
              if (!target) return
              const input = target.input
              const start = input.selectionStart ?? input.value.length
              const end = input.selectionEnd ?? start
              const value = input.value.slice(0, start) + code.code + input.value.slice(end)
              const setter = Object.getOwnPropertyDescriptor(HTMLInputElement.prototype, 'value')?.set
              setter?.call(input, value)
              input.dispatchEvent(new Event('input', { bubbles: true }))
              input.focus()
              input.setSelectionRange(start + code.code.length, start + code.code.length)
            }}
          >{code.label}</button>
        ))}
      </div>
      <div className="pr-hint">Click in a section, then a button to insert a field. &amp;"Font,Bold" and &amp;12 (size) work too.</div>
      {row('oddHeader', 'Header')}
      {row('oddFooter', 'Footer')}
      <label><input type="checkbox" checked={!!hf.differentFirst} onChange={(event) => change((c) => ({ ...c, headerFooter: { ...c.headerFooter, differentFirst: event.target.checked } }))} /> Different first page (no header or footer on page 1)</label>
      <label><input type="checkbox" checked={!!hf.differentOddEven} onChange={(event) => change((c) => ({ ...c, headerFooter: { ...c.headerFooter, differentOddEven: event.target.checked, evenHeader: c.headerFooter?.evenHeader ?? c.headerFooter?.oddHeader, evenFooter: c.headerFooter?.evenFooter ?? c.headerFooter?.oddFooter } }))} /> Different odd and even pages</label>
      <label><input type="checkbox" checked={hf.scaleWithDoc !== false} onChange={(event) => change((c) => ({ ...c, headerFooter: { ...c.headerFooter, scaleWithDoc: event.target.checked } }))} /> Scale with document</label>
      <label><input type="checkbox" checked={hf.alignWithMargins !== false} onChange={(event) => change((c) => ({ ...c, headerFooter: { ...c.headerFooter, alignWithMargins: event.target.checked } }))} /> Align with page margins</label>
    </>
  )
}

function SectionInput({ value, label, onFocus, onCommit }: { value: string; label: string; onFocus(input: HTMLInputElement): void; onCommit(text: string): void }) {
  const [text, setText] = useState(value)
  useEffect(() => setText(value), [value])
  return (
    <input
      className="pr-input"
      aria-label={label}
      value={text}
      onFocus={(event) => onFocus(event.currentTarget)}
      onChange={(event) => setText(event.target.value)}
      onBlur={() => text !== value && onCommit(text)}
      onKeyDown={(event) => {
        if (event.key === 'Enter') {
          event.preventDefault()
          if (text !== value) onCommit(text)
        }
      }}
    />
  )
}

function SheetTab({ settings, change, controller }: { settings: PrintSettings; change: Change; controller: PrintController }) {
  const useSelection = (apply: (refs: ReturnType<PrintController['selection']>) => void) => () => {
    const ranges = controller.selection()
    if (ranges.length) apply(ranges)
  }
  return (
    <>
      <label className="pr-row">
        <span>Print area</span>
        <CommitField
          label="Print area"
          placeholder="Whole sheet"
          value={(settings.printArea ?? []).join(',')}
          onCommit={(text) => {
            const areas = parseAreaList(text)
            if (areas === null) return false
            change((c) => ({ ...c, printArea: areas.length ? areas : undefined }))
            return true
          }}
        />
        <button type="button" className="pr-small" title="Use the selected cells" onClick={useSelection((ranges) => change({ printArea: ranges.map(areaRef) }))}>Selection</button>
      </label>
      <fieldset className="pr-group">
        <legend>Print titles</legend>
        <label className="pr-row">
          <span>Rows to repeat at top</span>
          <CommitField
            label="Rows to repeat at top"
            placeholder="e.g. 1:1"
            value={settings.printTitles?.rows ? `$${settings.printTitles.rows.replace(':', ':$')}` : ''}
            onCommit={(text) => {
              const rows = parseTitleRows(text)
              if (rows === null) return false
              change((c) => ({ ...c, printTitles: { ...c.printTitles, rows } }))
              return true
            }}
          />
          <button type="button" className="pr-small" title="Rows of the selected cells" onClick={useSelection((ranges) => change((c) => ({ ...c, printTitles: { ...c.printTitles, rows: `${ranges[0].startRow + 1}:${ranges[0].endRow + 1}` } })))}>Selection</button>
        </label>
        <label className="pr-row">
          <span>Columns to repeat at left</span>
          <CommitField
            label="Columns to repeat at left"
            placeholder="e.g. A:A"
            value={settings.printTitles?.columns ? `$${settings.printTitles.columns.replace(':', ':$')}` : ''}
            onCommit={(text) => {
              const columns = parseTitleColumns(text)
              if (columns === null) return false
              change((c) => ({ ...c, printTitles: { ...c.printTitles, columns } }))
              return true
            }}
          />
          <button
            type="button"
            className="pr-small"
            title="Columns of the selected cells"
            onClick={useSelection((ranges) => change((c) => ({ ...c, printTitles: { ...c.printTitles, columns: areaRef({ startRow: 0, endRow: 0, startColumn: ranges[0].startColumn, endColumn: ranges[0].endColumn }).replace(/\d+/g, '') || undefined } })))}
          >Selection</button>
        </label>
      </fieldset>
      <fieldset className="pr-group">
        <legend>Print</legend>
        <label><input type="checkbox" checked={!!settings.gridLines} onChange={(event) => change({ gridLines: event.target.checked })} /> Gridlines</label>
        <label><input type="checkbox" checked={!!settings.headings} onChange={(event) => change({ headings: event.target.checked })} /> Row and column headings</label>
        <label><input type="checkbox" checked={!!settings.blackAndWhite} onChange={(event) => change({ blackAndWhite: event.target.checked })} /> Black and white (kept for Excel)</label>
        <label><input type="checkbox" checked={!!settings.draft} onChange={(event) => change({ draft: event.target.checked })} /> Draft quality (kept for Excel)</label>
      </fieldset>
      <fieldset className="pr-group">
        <legend>Page order</legend>
        <label><input type="radio" name="pr-order" checked={settings.pageOrder !== 'overThenDown'} onChange={() => change({ pageOrder: 'downThenOver' })} /> Down, then over</label>
        <label><input type="radio" name="pr-order" checked={settings.pageOrder === 'overThenDown'} onChange={() => change({ pageOrder: 'overThenDown' })} /> Over, then down</label>
      </fieldset>
      <div className="pr-buttons">
        <button type="button" onClick={() => change((c) => ({ ...c, rowBreaks: undefined, colBreaks: undefined }))} disabled={!settings.rowBreaks?.length && !settings.colBreaks?.length}>
          Reset all page breaks ({(settings.rowBreaks?.length ?? 0) + (settings.colBreaks?.length ?? 0)})
        </button>
      </div>
    </>
  )
}
