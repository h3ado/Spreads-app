/**
 * The dialogs of Excel's ribbon buttons that this app had none for: Fill Series, Move or Copy
 * Sheet, Tab Colour, Row Height and Column Width, Symbol, Recommended PivotTables, Workbook
 * Statistics, the read-only question on opening, and the list of a function category under
 * Formulas › More Functions. A lazy chunk (./index.ts imports it when a button is first used).
 */
import { type ReactNode, useEffect, useId, useMemo, useRef, useState } from 'react'
import { createRoot } from 'react-dom/client'
import '../io/ui/io-ui.css'
import './xl.css'
import type { PivotIdea } from './recommend-pivots'
import type { DateUnit, SeriesType } from './series'
import type { WorkbookStatistics } from './stats'

/** Mounts a dialog on the page; `done` unmounts it and resolves. */
function show<T>(render: (done: (value: T) => void) => ReactNode, cancelled: T): Promise<T> {
  return new Promise((resolve) => {
    const host = document.createElement('div')
    document.body.append(host)
    const previous = document.activeElement as HTMLElement | null
    const root = createRoot(host)
    let open = true
    const done = (value: T) => {
      if (!open) return
      open = false
      root.unmount()
      host.remove()
      previous?.focus?.()
      resolve(value)
    }
    root.render(render(done))
    void cancelled
  })
}

function Modal({ title, wide, onCancel, onSubmit, children, actions }: { title: string; wide?: boolean; onCancel: () => void; onSubmit?: () => void; children: ReactNode; actions: ReactNode }) {
  const id = useId()
  const box = useRef<HTMLFormElement>(null)
  useEffect(() => {
    const first = box.current?.querySelector<HTMLElement>('[data-autofocus], input, select, button')
    first?.focus()
    if (first instanceof HTMLInputElement && first.type === 'text') first.select()
  }, [])
  return (
    <div className="io-modal" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget) onCancel() }}>
      <form
        ref={box}
        className={`io-modal__box xl-dialog${wide ? ' xl-dialog--wide' : ''}`}
        role="dialog"
        aria-modal="true"
        aria-labelledby={id}
        onSubmit={(event) => {
          event.preventDefault()
          onSubmit?.()
        }}
        onKeyDown={(event) => {
          event.stopPropagation()
          if (event.key === 'Escape') onCancel()
        }}
      >
        <h2 id={id}>{title}</h2>
        {children}
        <div className="io-modal__actions">{actions}</div>
      </form>
    </div>
  )
}

// ------------------------------------------------------------------ a number (Row Height, Column Width)

export function askNumber(options: { title: string; label: string; initial: number; min: number; max: number; unit: string }): Promise<number | null> {
  function Ask({ done }: { done: (value: number | null) => void }) {
    const [text, setText] = useState(String(options.initial))
    const value = Number(text.replace(',', '.'))
    const valid = text.trim() !== '' && Number.isFinite(value) && value >= options.min && value <= options.max
    return (
      <Modal title={options.title} onCancel={() => done(null)} onSubmit={() => valid && done(value)} actions={<>
        <button type="button" onClick={() => done(null)}>Cancel</button>
        <button type="submit" disabled={!valid}>OK</button>
      </>}>
        <label className="xl-field">
          <span>{options.label}</span>
          <input type="text" inputMode="decimal" aria-label={options.label} autoComplete="off" value={text} onChange={(event) => setText(event.target.value)} />
        </label>
        <p className="xl-hint">{options.unit}: {options.min} to {options.max}.</p>
      </Modal>
    )
  }
  return show<number | null>((done) => <Ask done={done} />, null)
}

// ------------------------------------------------------------------ Fill › Series

export interface SeriesChoice {
  along: 'rows' | 'columns'
  type: SeriesType | 'autofill'
  dateUnit: DateUnit
  step: number
  stop: number | null
}

export function askSeries(initial: { along: 'rows' | 'columns'; date: boolean }): Promise<SeriesChoice | null> {
  function Series({ done }: { done: (value: SeriesChoice | null) => void }) {
    const [along, setAlong] = useState(initial.along)
    const [type, setType] = useState<SeriesChoice['type']>(initial.date ? 'date' : 'linear')
    const [dateUnit, setDateUnit] = useState<DateUnit>('day')
    const [step, setStep] = useState('1')
    const [stop, setStop] = useState('')
    const stepValue = Number(step.replace(',', '.'))
    const stopValue = stop.trim() === '' ? null : Number(stop.replace(',', '.'))
    const valid = step.trim() !== '' && Number.isFinite(stepValue) && (stopValue === null || Number.isFinite(stopValue))
    const radio = <T extends string>(name: string, value: T, current: T, set: (next: T) => void, label: string) => (
      <label className="xl-radio"><input type="radio" name={name} checked={current === value} onChange={() => set(value)} /> {label}</label>
    )
    return (
      <Modal title="Series" onCancel={() => done(null)} onSubmit={() => valid && done({ along, type, dateUnit, step: stepValue, stop: stopValue })} actions={<>
        <button type="button" onClick={() => done(null)}>Cancel</button>
        <button type="submit" disabled={!valid}>OK</button>
      </>}>
        <div className="xl-columns">
          <fieldset>
            <legend>Series in</legend>
            {radio('xl-along', 'rows', along, setAlong, 'Rows')}
            {radio('xl-along', 'columns', along, setAlong, 'Columns')}
          </fieldset>
          <fieldset>
            <legend>Type</legend>
            {radio('xl-type', 'linear', type, setType, 'Linear')}
            {radio('xl-type', 'growth', type, setType, 'Growth')}
            {radio('xl-type', 'date', type, setType, 'Date')}
            {radio('xl-type', 'autofill', type, setType, 'AutoFill')}
          </fieldset>
          <fieldset disabled={type !== 'date'}>
            <legend>Date unit</legend>
            {radio('xl-unit', 'day', dateUnit, setDateUnit, 'Day')}
            {radio('xl-unit', 'weekday', dateUnit, setDateUnit, 'Weekday')}
            {radio('xl-unit', 'month', dateUnit, setDateUnit, 'Month')}
            {radio('xl-unit', 'year', dateUnit, setDateUnit, 'Year')}
          </fieldset>
        </div>
        <div className="xl-columns">
          <label className="xl-field"><span>Step value</span><input type="text" inputMode="decimal" aria-label="Step value" disabled={type === 'autofill'} value={step} onChange={(event) => setStep(event.target.value)} /></label>
          <label className="xl-field"><span>Stop value</span><input type="text" inputMode="decimal" aria-label="Stop value" disabled={type === 'autofill'} value={stop} onChange={(event) => setStop(event.target.value)} /></label>
        </div>
      </Modal>
    )
  }
  return show<SeriesChoice | null>((done) => <Series done={done} />, null)
}

// ------------------------------------------------------------------ Format › Move or Copy Sheet

export function askMoveCopy(sheets: string[], current: string): Promise<{ before: number; copy: boolean } | null> {
  function MoveCopy({ done }: { done: (value: { before: number; copy: boolean } | null) => void }) {
    const [before, setBefore] = useState(sheets.length)
    const [copy, setCopy] = useState(false)
    return (
      <Modal title="Move or Copy" onCancel={() => done(null)} onSubmit={() => done({ before, copy })} actions={<>
        <button type="button" onClick={() => done(null)}>Cancel</button>
        <button type="submit">OK</button>
      </>}>
        <p className="xl-hint">Move “{current}” before the sheet:</p>
        <select className="xl-list" size={Math.min(8, sheets.length + 1)} aria-label="Before sheet" value={before} onChange={(event) => setBefore(Number(event.target.value))}>
          {sheets.map((name, index) => <option key={name} value={index}>{name}</option>)}
          <option value={sheets.length}>(move to end)</option>
        </select>
        <label className="xl-radio"><input type="checkbox" checked={copy} onChange={(event) => setCopy(event.target.checked)} /> Create a copy</label>
      </Modal>
    )
  }
  return show<{ before: number; copy: boolean } | null>((done) => <MoveCopy done={done} />, null)
}

// ------------------------------------------------------------------ Format › Tab Colour

/** Excel's standard colours, then a row of softer ones. */
export const TAB_COLOURS: ReadonlyArray<[name: string, hex: string]> = [
  ['Dark Red', '#C00000'], ['Red', '#FF0000'], ['Orange', '#FFC000'], ['Yellow', '#FFFF00'], ['Light Green', '#92D050'],
  ['Green', '#00B050'], ['Light Blue', '#00B0F0'], ['Blue', '#0070C0'], ['Dark Blue', '#002060'], ['Purple', '#7030A0'],
  ['Rose', '#F4B6C2'], ['Peach', '#F8CBAD'], ['Sand', '#FFE699'], ['Mint', '#C6E0B4'], ['Sky', '#BDD7EE'],
  ['Lavender', '#D9C3E6'], ['Grey', '#A6A6A6'], ['Dark Grey', '#595959'], ['Black', '#000000'], ['White', '#FFFFFF'],
]

/** Resolves to a colour, '' for no colour, or null when cancelled. */
export function askColour(title: string, current: string | undefined): Promise<string | null> {
  return show<string | null>((done) => (
    <Modal title={title} onCancel={() => done(null)} actions={<>
      <button type="button" onClick={() => done('')}>No Colour</button>
      <button type="button" onClick={() => done(null)}>Cancel</button>
    </>}>
      <div className="xl-swatches" role="group" aria-label="Colours">
        {TAB_COLOURS.map(([name, hex]) => (
          <button key={hex} type="button" className="xl-swatch" aria-label={name} title={name} aria-pressed={current?.toLowerCase() === hex.toLowerCase()} style={{ background: hex }} onClick={() => done(hex)} />
        ))}
      </div>
    </Modal>
  ), null)
}

// ------------------------------------------------------------------ Insert › Symbol

const SYMBOL_GROUPS: ReadonlyArray<[name: string, symbols: string]> = [
  ['Currency', '€£¥¢₹₽₩₪₫₺₴฿₦₱'],
  ['Maths', '±×÷≠≈≤≥∞√∑∏∫∂∆πµ°‰∝∈∩∪⊂⊃'],
  ['Arrows', '←↑→↓↔↕⇐⇑⇒⇓⇔↗↘↙↖'],
  ['Marks', '©®™§¶†‡•…–—‘’“”«»¡¿✓✗★☆'],
  ['Fractions and powers', '½⅓⅔¼¾⅛⅜⅝⅞¹²³⁴⁵⁶⁷⁸⁹⁰'],
  ['Greek', 'αβγδεζηθλμνξρστφχψωΓΔΘΛΞΠΣΦΨΩ'],
]

/** Stays open; each chosen symbol is passed to `insert`. Resolves when closed. */
export function openSymbols(insert: (symbol: string) => void): Promise<void> {
  function Symbols({ done }: { done: () => void }) {
    const [last, setLast] = useState('')
    return (
      <Modal title="Symbol" wide onCancel={done} actions={<>
        <span className="xl-hint xl-grow" aria-live="polite">{last ? `Inserted ${last}` : 'Choose a symbol to add it to the cell.'}</span>
        <button type="button" onClick={done}>Close</button>
      </>}>
        {SYMBOL_GROUPS.map(([name, symbols]) => (
          <div key={name} className="xl-symbols" role="group" aria-label={name}>
            <div className="xl-symbols__name">{name}</div>
            {[...symbols].map((symbol) => (
              <button key={symbol} type="button" className="xl-symbol" aria-label={`Insert ${symbol}`} onClick={() => { insert(symbol); setLast(symbol) }}>{symbol}</button>
            ))}
          </div>
        ))}
      </Modal>
    )
  }
  return show<void>((done) => <Symbols done={() => done()} />, undefined)
}

// ------------------------------------------------------------------ Insert › Recommended PivotTables

export function askPivotIdea(ideas: PivotIdea[]): Promise<number | null> {
  function Ideas({ done }: { done: (value: number | null) => void }) {
    const [chosen, setChosen] = useState(0)
    return (
      <Modal title="Recommended PivotTables" wide onCancel={() => done(null)} onSubmit={() => done(chosen)} actions={<>
        <button type="button" onClick={() => done(null)}>Cancel</button>
        <button type="submit">OK</button>
      </>}>
        <div className="xl-ideas" role="radiogroup" aria-label="PivotTables">
          {ideas.map((idea, index) => (
            <label key={idea.title} className="xl-idea" data-chosen={chosen === index}>
              <input type="radio" name="xl-idea" checked={chosen === index} onChange={() => setChosen(index)} />
              <span className="xl-idea__title">{idea.title}</span>
              <table className="xl-idea__table">
                <tbody>
                  {idea.preview.map((row, r) => <tr key={r}>{row.map((cell, c) => (r === 0 ? <th key={c}>{cell}</th> : <td key={c}>{cell}</td>))}</tr>)}
                </tbody>
              </table>
            </label>
          ))}
        </div>
      </Modal>
    )
  }
  return show<number | null>((done) => <Ideas done={done} />, null)
}

// ------------------------------------------------------------------ Review › Workbook Statistics

export function showStatistics(stats: WorkbookStatistics): Promise<void> {
  const row = (label: string, value: string | number) => <tr key={label}><th scope="row">{label}</th><td>{value}</td></tr>
  return show<void>((done) => (
    <Modal title="Workbook Statistics" onCancel={() => done()} onSubmit={() => done()} actions={<button type="submit" data-autofocus>Close</button>}>
      <table className="xl-stats">
        <thead><tr><th colSpan={2} scope="colgroup">Current sheet: {stats.sheet.name}</th></tr></thead>
        <tbody>
          {row('End of sheet', stats.sheet.endOfSheet)}
          {row('Cells with data', stats.sheet.cellsWithData)}
          {row('Tables', stats.sheet.tables)}
          {row('Formulas', stats.sheet.formulas)}
          {row('Charts', stats.sheet.charts)}
          {row('Comments', stats.sheet.comments)}
        </tbody>
        <thead><tr><th colSpan={2} scope="colgroup">Workbook</th></tr></thead>
        <tbody>
          {row('Sheets', stats.workbook.sheets)}
          {row('Cells with data ', stats.workbook.cellsWithData)}
          {row('Tables ', stats.workbook.tables)}
          {row('Formulas ', stats.workbook.formulas)}
          {row('Charts ', stats.workbook.charts)}
          {row('Comments ', stats.workbook.comments)}
        </tbody>
      </table>
    </Modal>
  ), undefined)
}

// ------------------------------------------------------------------ a yes/no question

export function askYesNo(options: { title: string; message: string; yes: string; no: string }): Promise<boolean | null> {
  return show<boolean | null>((done) => (
    <Modal title={options.title} onCancel={() => done(null)} onSubmit={() => done(true)} actions={<>
      <button type="button" onClick={() => done(false)}>{options.no}</button>
      <button type="submit" data-autofocus>{options.yes}</button>
    </>}>
      <p className="xl-message">{options.message}</p>
    </Modal>
  ), null)
}

// ------------------------------------------------------------------ a list to pick from (a function category)

export function pickFromList(options: { title: string; items: Array<{ name: string; description?: string }>; anchor?: DOMRect | null }): Promise<string | null> {
  function List({ done }: { done: (value: string | null) => void }) {
    const [filter, setFilter] = useState('')
    const shown = useMemo(() => {
      const needle = filter.trim().toUpperCase()
      return needle ? options.items.filter((item) => item.name.includes(needle)) : options.items
    }, [filter])
    return (
      <Modal title={options.title} onCancel={() => done(null)} onSubmit={() => shown[0] && done(shown[0].name)} actions={<button type="button" onClick={() => done(null)}>Cancel</button>}>
        <input type="text" aria-label="Search functions" placeholder="Search" autoComplete="off" spellCheck={false} value={filter} onChange={(event) => setFilter(event.target.value)} />
        <div className="xl-functions" role="listbox" aria-label={options.title}>
          {shown.map((item) => (
            <button key={item.name} type="button" role="option" aria-selected="false" className="xl-function" title={item.description} onClick={() => done(item.name)}>
              <span className="xl-function__name">{item.name}</span>
              {item.description ? <span className="xl-function__about">{item.description}</span> : null}
            </button>
          ))}
          {shown.length ? null : <p className="xl-hint">No function matches.</p>}
        </div>
      </Modal>
    )
  }
  return show<string | null>((done) => <List done={done} />, null)
}
