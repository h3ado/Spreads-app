import { useEffect, useId, useRef, useState } from 'react'
import '../../io/ui/io-ui.css'
import './present.css'
import { useExitRef } from '../../app/motion'

export type ExportChoice = { type: 'selection' } | { type: 'chart'; id: string } | { type: 'notebook'; id: string }

export interface BoardPackChoice {
  format: 'pdf' | 'docx'
  title: string
  subtitle: string
  company: string
  date: Date
  confidential: boolean
}

const key = (choice: ExportChoice) => (choice.type === 'selection' ? 'selection' : `${choice.type}:${choice.id}`)

/** Runs an export; shows "Exporting…", then closes, or keeps the dialog open with the error. */
function useRun(onClose: () => void) {
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState<string | null>(null)
  const run = async (action: () => Promise<string | null>) => {
    setBusy(true)
    setError(null)
    try {
      await action()
      onClose()
    } catch (problem) {
      setError(`Could not export: ${problem instanceof Error ? problem.message : String(problem)}`)
      setBusy(false)
    }
  }
  return { busy, error, run }
}

/** Export › PowerPoint (.pptx)… / Word (.docx)…: what to export. */
export function ExportDialog({ kind, choices, initial, onExport, onClose }: {
  kind: 'pptx' | 'docx'
  choices: Array<{ choice: ExportChoice; label: string }>
  initial?: ExportChoice
  onExport: (choice: ExportChoice) => Promise<string | null>
  onClose: () => void
}) {
  const [selected, setSelected] = useState(initial ? key(initial) : choices[0] ? key(choices[0].choice) : '')
  const { busy, error, run } = useRun(onClose)
  const first = useRef<HTMLInputElement>(null)
  const titleId = useId()
  const noteId = useId()
  useEffect(() => first.current?.focus(), [])
  const name = kind === 'pptx' ? 'PowerPoint' : 'Word'
  const chosen = choices.find((c) => key(c.choice) === selected)?.choice
  // Pops in (app.css) and fades out when closed, without holding up the close (src/app/motion.ts).
  const exitRef = useExitRef()
  return (
    <div ref={exitRef} className="io-modal" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget && !busy) onClose() }}>
      <form
        className="io-modal__box pres-dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby={titleId}
        aria-describedby={noteId}
        onSubmit={(event) => {
          event.preventDefault()
          if (chosen && !busy) void run(() => onExport(chosen))
        }}
        onKeyDown={(event) => { if (event.key === 'Escape' && !busy) onClose() }}
      >
        <h2 id={titleId}>Export to {name} ({kind === 'pptx' ? '.pptx' : '.docx'})</h2>
        <p id={noteId} className="pres-dialog__note">
          {kind === 'pptx'
            ? 'Cells become a native PowerPoint table (16:9 slides) with the numbers as they show; charts become pictures; a notebook gets a slide per section.'
            : 'Cells become a Word table with the numbers as they show; charts become pictures; a notebook keeps its headings, text, tables and charts. Page numbers are in the footer.'}
        </p>
        {choices.length
          ? (
            <fieldset className="pres-dialog__choices">
              <legend>Export</legend>
              {choices.map(({ choice, label }, i) => (
                <label key={key(choice)}>
                  <input ref={i === 0 ? first : undefined} type="radio" name="pres-choice" value={key(choice)} checked={selected === key(choice)} disabled={busy} onChange={() => setSelected(key(choice))} />
                  <span>{label}</span>
                </label>
              ))}
            </fieldset>
          )
          : <p className="io-modal__error" role="alert">Select some cells, or add a chart or a notebook, to export.</p>}
        {error && <p className="io-modal__error" role="alert">{error}</p>}
        {busy && <p className="io-modal__busy" role="status">Exporting…</p>}
        <div className="io-modal__actions">
          <button type="button" onClick={onClose} disabled={busy}>Cancel</button>
          <button type="submit" disabled={!chosen || busy}>Export</button>
        </div>
      </form>
    </div>
  )
}

const isoDate = (date: Date) => date.toISOString().slice(0, 10)

/** Notebook › Export › Board pack…: cover page details. */
export function BoardPackDialog({ format, defaults, onExport, onClose }: {
  format: 'pdf' | 'docx'
  defaults: { title: string; company: string }
  onExport: (choice: BoardPackChoice) => Promise<string | null>
  onClose: () => void
}) {
  const [title, setTitle] = useState(defaults.title)
  const [subtitle, setSubtitle] = useState('')
  const [company, setCompany] = useState(defaults.company)
  const [date, setDate] = useState(isoDate(new Date()))
  const [confidential, setConfidential] = useState(true)
  const { busy, error, run } = useRun(onClose)
  const first = useRef<HTMLInputElement>(null)
  const titleId = useId()
  const noteId = useId()
  useEffect(() => first.current?.focus(), [])
  const parsed = /^\d{4}-\d{2}-\d{2}$/.test(date) ? new Date(`${date}T00:00:00Z`) : null
  const ready = !!title.trim() && !!parsed && !Number.isNaN(parsed.getTime()) && !busy
  // Pops in (app.css) and fades out when closed, without holding up the close (src/app/motion.ts).
  const exitRef = useExitRef()
  return (
    <div ref={exitRef} className="io-modal" role="presentation" onMouseDown={(event) => { if (event.target === event.currentTarget && !busy) onClose() }}>
      <form
        className="io-modal__box pres-dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby={titleId}
        aria-describedby={noteId}
        onSubmit={(event) => {
          event.preventDefault()
          if (ready) void run(() => onExport({ format, title: title.trim(), subtitle: subtitle.trim(), company: company.trim(), date: parsed!, confidential }))
        }}
        onKeyDown={(event) => { if (event.key === 'Escape' && !busy) onClose() }}
      >
        <h2 id={titleId}>Board pack ({format === 'pdf' ? 'PDF' : 'Word'})</h2>
        <p id={noteId} className="pres-dialog__note">A cover page, a table of contents with page numbers, then each section of the notebook on its own page, with “Page X of Y” in the footer.</p>
        <label className="pres-dialog__field">Title<input ref={first} value={title} disabled={busy} maxLength={200} onChange={(event) => setTitle(event.target.value)} /></label>
        <label className="pres-dialog__field">Subtitle<input value={subtitle} disabled={busy} maxLength={200} onChange={(event) => setSubtitle(event.target.value)} /></label>
        <label className="pres-dialog__field">Company name<input value={company} disabled={busy} maxLength={200} onChange={(event) => setCompany(event.target.value)} /></label>
        <label className="pres-dialog__field">Date<input type="date" value={date} disabled={busy} onChange={(event) => setDate(event.target.value)} /></label>
        <label className="pres-dialog__check"><input type="checkbox" checked={confidential} disabled={busy} onChange={(event) => setConfidential(event.target.checked)} /><span>“Confidential” in the header</span></label>
        {error && <p className="io-modal__error" role="alert">{error}</p>}
        {busy && <p className="io-modal__busy" role="status">Building the board pack…</p>}
        <div className="io-modal__actions">
          <button type="button" onClick={onClose} disabled={busy}>Cancel</button>
          <button type="submit" disabled={!ready}>Export</button>
        </div>
      </form>
    </div>
  )
}
