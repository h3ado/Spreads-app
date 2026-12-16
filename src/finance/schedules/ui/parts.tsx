/**
 * Pieces the schedule and consolidation dialogs share: a table editor for lists (assets,
 * contracts, rounds…; every input named by row and column), the dialog frame (title, body, the
 * live preview and Build), and the timeline / place / model-link fields. Workbook text (sheet,
 * timeline and model names) is rendered as text. CSS: ../../templates/ui/model-builder.css (`msb-`).
 */
import { type ReactNode, useEffect, useMemo, useRef } from 'react'
import { columnLabel } from '../../../audit/formula/parse'
import { useEscapeToClose } from '../../../app/use-escape'
import { parseCell } from '../../../io/a1'
import type { BlockPlacement, BlockTimeline } from '../../blocks/common'
import { Field, num, type PlacementDraft, PlacementFields, type TimelineDraft, TimelineFields } from '../../blocks/ui/form'
import type { BlockDialogHost } from '../../blocks/ui/DebtDialog'
import { listTimelines } from '../../timeline/api'
import type { ModelTarget, SchedulePreview } from '../common'

export type Row = Record<string, string>

export interface TableColumn {
  key: string
  label: string
  kind?: 'text' | 'number' | 'date' | 'select'
  options?: ReadonlyArray<readonly [string, string]>
}

/** A list as a table of inputs, with Add and Remove. */
export function TableEditor({ caption, item, rows, columns, onChange, make, min = 1, max = 20 }: {
  caption: string
  /** One row's noun, for the input and button names ("Asset 2 cost", "Remove asset 2"). */
  item: string
  rows: Row[]
  columns: TableColumn[]
  onChange(rows: Row[]): void
  make(index: number): Row
  min?: number
  max?: number
}) {
  const set = (i: number, key: string, value: string) => onChange(rows.map((r, j) => (j === i ? { ...r, [key]: value } : r)))
  return (
    <fieldset className="msb-group">
      <legend>{caption}</legend>
      <div className="msb-wide msb-table-wrap">
        <table className="msb-table">
          <thead>
            <tr>{columns.map((c) => <th key={c.key} scope="col">{c.label}</th>)}<th scope="col"><span className="msb-sr">Remove</span></th></tr>
          </thead>
          <tbody>
            {rows.map((r, i) => (
              <tr key={i}>
                {columns.map((c) => {
                  const name = `${item} ${i + 1} ${c.label.toLowerCase()}`
                  return (
                    <td key={c.key}>
                      {c.kind === 'select'
                        ? <select aria-label={name} value={r[c.key]} onChange={(event) => set(i, c.key, event.target.value)}>{(c.options ?? []).map(([value, text]) => <option key={value} value={value}>{text}</option>)}</select>
                        : <input aria-label={name} type={c.kind ?? 'number'} step={c.kind === 'number' || !c.kind ? 'any' : undefined} inputMode={c.kind === 'number' || !c.kind ? 'decimal' : undefined} value={r[c.key]} onChange={(event) => set(i, c.key, event.target.value)} />}
                    </td>
                  )
                })}
                <td><button type="button" aria-label={`Remove ${item.toLowerCase()} ${i + 1}`} disabled={rows.length <= min} onClick={() => onChange(rows.filter((_, j) => j !== i))}>−</button></td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div className="msb-group-head">
        <span className="msb-grow" />
        <button type="button" disabled={rows.length >= max} onClick={() => onChange([...rows, make(rows.length)])}>{`Add ${item.toLowerCase()}`}</button>
      </div>
    </fieldset>
  )
}

export function DialogFrame({ host, id, title, preview, problem, error, busy, onSubmit, children }: {
  host: BlockDialogHost
  id: string
  title: string
  preview: string | null
  problem: string | null
  error: string | null
  busy: boolean
  onSubmit(): void
  children: ReactNode
}) {
  useEscapeToClose(() => host.close())
  const body = useRef<HTMLFormElement>(null)
  useEffect(() => {
    body.current?.querySelector<HTMLElement>('input, select, button')?.focus()
  }, [])
  return (
    <div className="msb-overlay" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && host.close()}>
      <div className="msb-dialog" role="dialog" aria-modal="true" aria-labelledby={`${id}-title`}>
        <div className="msb-head">
          <h2 id={`${id}-title`}>{title}</h2>
          <button type="button" className="msb-close" aria-label="Close" onClick={() => host.close()}>×</button>
        </div>
        <form ref={body} className="msb-body" aria-label={title} onSubmit={(event) => { event.preventDefault(); onSubmit() }}>
          {children}
          <button type="submit" hidden aria-hidden="true" tabIndex={-1} />
        </form>
        <div className="msb-foot">
          <div className="msb-foot-status">
            <p className="msb-preview" aria-live="polite">{preview ?? problem ?? ''}</p>
            {error && <p className="msb-error" role="alert">{error}</p>}
          </div>
          <button type="button" onClick={() => host.close()}>Cancel</button>
          <button type="button" className="msb-primary" disabled={busy || !!problem} onClick={onSubmit}>{busy ? 'Building…' : 'Build'}</button>
        </div>
      </div>
    </div>
  )
}

export interface SiteDraft extends TimelineDraft, PlacementDraft {
  /** Index into the model targets, or '' for no link. */
  link: string
}

export const initialSite = (t: BlockTimeline, sheetId: string): SiteDraft => {
  const n = t.kind === 'new' ? t : null
  return { timeline: '', start: n?.firstPeriodStart ?? '', periodicity: n?.periodicity ?? 'year', fye: String(n?.fiscalYearEndMonth ?? 12), count: String(n?.count ?? 6), where: 'new', sheetId, cell: 'A1', link: '' }
}

/** The timeline and place a site draft stands for (a linked schedule: the model's timeline, a new sheet). */
export function siteOptions(d: SiteDraft, models: ModelTarget[]): { timeline: BlockTimeline; placement: BlockPlacement; link: ModelTarget | null; cellProblem: string | null } {
  const link = d.link === '' ? null : models[Number(d.link)] ?? null
  const at = d.where === 'at' ? parseCell(d.cell) : null
  return {
    link,
    timeline: link ? { kind: 'existing', name: link.timelineName } : d.timeline ? { kind: 'existing', name: d.timeline } : { kind: 'new', firstPeriodStart: d.start, periodicity: d.periodicity, count: num(d.count), fiscalYearEndMonth: Number(d.fye) },
    placement: link || d.where === 'new' ? { kind: 'new-sheet' } : { kind: 'at', sheetId: d.sheetId, row: at?.row ?? -1, column: at?.column ?? 0 },
    cellProblem: !link && d.where === 'at' && !at ? 'Enter the top-left cell, such as A40.' : null,
  }
}

/** Timeline, place and the optional link into a three-statement model. */
export function SiteFields({ host, draft, set, models, newSheetName, countHelp, linkHelp, timeline = true }: {
  host: BlockDialogHost
  draft: SiteDraft
  set(patch: Partial<SiteDraft>): void
  models: ModelTarget[]
  newSheetName: string
  countHelp: string
  linkHelp: string
  timeline?: boolean
}) {
  const unitId = host.api.getActiveWorkbook()?.getId() ?? ''
  const timelines = unitId ? listTimelines(unitId) : []
  const sheets = useMemo(() => (host.api.getActiveWorkbook()?.getSheets() ?? []).map((s) => ({ id: s.getSheetId(), name: s.getSheetName() })), [host.api])
  return (<>
    <fieldset className="msb-group">
      <legend>Three-statement model</legend>
      <Field label="Link into" wide help={models.length ? linkHelp : 'No three-statement model in this workbook (Finance › Build Model › Three-Statement Model…). The schedule stands alone.'}>
        <select value={draft.link} disabled={!models.length} onChange={(event) => set({ link: event.target.value })}>
          <option value="">Don’t link (standalone)</option>
          {models.map((m, i) => <option key={m.title} value={String(i)}>{m.title}</option>)}
        </select>
      </Field>
    </fieldset>
    {!draft.link && timeline && <TimelineFields draft={draft} set={set} timelines={timelines} newLabel="New timeline on the block’s sheet" countHelp={countHelp} />}
    {!draft.link && <PlacementFields draft={draft} set={set} sheets={sheets} newSheetName={newSheetName} />}
  </>)
}

/** "New sheet Leases, A1:J40 (40 rows), 20 periods. One undo step." */
export function describePreview(p: SchedulePreview, unit = 'periods'): string {
  return `${p.isNewSheet ? 'New sheet' : 'Sheet'} ${p.sheetName}, ${columnLabel(p.firstColumn)}${p.firstRow + 1}:${columnLabel(p.lastColumn)}${p.lastRow + 1} (${p.lastRow - p.firstRow + 1} rows), ${p.columns} ${unit}${p.linked ? `; rewrites ${p.linked} model cells to read it` : ''}. One undo step.`
}

export const message = (reason: unknown): string => (reason instanceof Error ? reason.message : String(reason))
