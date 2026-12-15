/**
 * Form pieces shared by the block dialogs: a labelled field with help text under it (linked by
 * aria-describedby, so the help is read but is not part of the field's name), and the placement
 * and timeline fieldsets both dialogs use. CSS: ../../templates/ui/model-builder.css (`msb-`).
 */
import { cloneElement, type ReactElement, useId } from 'react'
import type { Timeline } from '../../timeline/model'
import { PERIODICITIES, PERIODICITY_LABEL, type Periodicity } from '../../timeline/model'

export function Field({ label, help, wide, children }: { label: string; help?: string; wide?: boolean; children: ReactElement<Record<string, unknown>> }) {
  const id = useId()
  const helpId = `${id}-help`
  return (
    <div className={`msb-field${wide ? ' msb-wide' : ''}`}>
      <label htmlFor={id}>{label}</label>
      {cloneElement(children, { id, ...(help ? { 'aria-describedby': helpId } : {}) })}
      {help && <span id={helpId} className="msb-help">{help}</span>}
    </div>
  )
}

export function Check({ label, checked, onChange, disabled, help }: { label: string; checked: boolean; onChange: (checked: boolean) => void; disabled?: boolean; help?: string }) {
  const id = useId()
  return (
    <div className="msb-field">
      <label className="msb-check">
        <input type="checkbox" disabled={disabled} checked={checked} aria-describedby={help ? `${id}-help` : undefined} onChange={(event) => onChange(event.target.checked)} />
        <span>{label}</span>
      </label>
      {help && <span id={`${id}-help`} className="msb-help">{help}</span>}
    </div>
  )
}

export const MONTH_NAMES = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']

export const num = (text: string): number => (text.trim() === '' ? Number.NaN : Number(text))
export const rate = (text: string): number => num(text) / 100
export const pct = (n: number): string => String(Math.round(n * 1_000_000) / 10_000)

/** "180, 60, 300" → [180, 60, 300]; NaN for anything that is not a number. */
export const list = (text: string): number[] => text.split(/[,;\s]+/).filter(Boolean).map((x) => Number(x))

export interface TimelineDraft {
  timeline: string // '' = new
  start: string
  periodicity: Periodicity
  fye: string
  count: string
}

export interface PlacementDraft {
  where: 'new' | 'at'
  sheetId: string
  cell: string
}

export function TimelineFields({ draft, set, timelines, newLabel, countHelp }: { draft: TimelineDraft; set: (patch: Partial<TimelineDraft>) => void; timelines: Timeline[]; newLabel: string; countHelp: string }) {
  return (
    <fieldset className="msb-group">
      <legend>Timeline</legend>
      <Field label="Timeline" wide help="The block’s columns are the timeline’s periods; interest and returns use each period’s days.">
        <select value={draft.timeline} onChange={(event) => set({ timeline: event.target.value })}>
          <option value="">{newLabel}</option>
          {timelines.map((t) => <option key={t.id} value={t.name}>{`Existing: ${t.name}`}</option>)}
        </select>
      </Field>
      {!draft.timeline && (<>
        <Field label="First period starts">
          <input type="date" value={draft.start} onChange={(event) => set({ start: event.target.value })} />
        </Field>
        <Field label="Period length">
          <select value={draft.periodicity} onChange={(event) => set({ periodicity: event.target.value as Periodicity })}>
            {PERIODICITIES.map((p) => <option key={p} value={p}>{PERIODICITY_LABEL[p]}</option>)}
          </select>
        </Field>
        <Field label="Fiscal year ends">
          <select value={draft.fye} onChange={(event) => set({ fye: event.target.value })}>
            {MONTH_NAMES.map((month, i) => <option key={month} value={String(i + 1)}>{month}</option>)}
          </select>
        </Field>
        <Field label="Periods" help={countHelp}>
          <input type="number" step="1" min="2" inputMode="numeric" value={draft.count} onChange={(event) => set({ count: event.target.value })} />
        </Field>
      </>)}
    </fieldset>
  )
}

export function PlacementFields({ draft, set, sheets, newSheetName }: { draft: PlacementDraft; set: (patch: Partial<PlacementDraft>) => void; sheets: Array<{ id: string; name: string }>; newSheetName: string }) {
  return (
    <fieldset className="msb-group">
      <legend>Place</legend>
      <Field label="Put the block on" help={`A new sheet is called “${newSheetName}” (or “${newSheetName} 2”…). On an existing sheet the block must not write over anything.`}>
        <select value={draft.where} onChange={(event) => set({ where: event.target.value as PlacementDraft['where'] })}>
          <option value="new">A new sheet</option>
          <option value="at">An existing sheet, at a cell</option>
        </select>
      </Field>
      {draft.where === 'at' && (<>
        <Field label="Sheet">
          <select value={draft.sheetId} onChange={(event) => set({ sheetId: event.target.value })}>
            {sheets.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
          </select>
        </Field>
        <Field label="Top-left cell" help="The title goes here; labels go down this column (with an existing timeline, its label column).">
          <input type="text" maxLength={10} value={draft.cell} onChange={(event) => set({ cell: event.target.value })} />
        </Field>
      </>)}
    </fieldset>
  )
}
