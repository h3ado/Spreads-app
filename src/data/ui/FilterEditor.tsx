/**
 * Editor for one column's filter, shared by the viewer's column menu and a pivot's
 * Filters shelf. What it offers depends on the column: a pick list of the distinct
 * values when there are few enough, plus text matching, number ranges or date ranges.
 */
import { useEffect, useMemo, useState } from 'react'
import { keyLabel } from '../db/filters'
import type { CellScalar, Column, Filter, TextOp } from '../model'

export interface DistinctValues {
  values: Array<{ value: CellScalar; count: number }>
  complete: boolean
}

interface Props {
  column: Column
  filter: Filter | null
  onChange(filter: Filter | null): void
  /** Loads the column's distinct values; when there are too many, the pick list is not offered. */
  loadDistinct(): Promise<DistinctValues>
}

type Mode = 'pick' | 'text' | 'range' | 'dates'

const TEXT_OPS: Array<[TextOp, string]> = [
  ['contains', 'contains'],
  ['equals', 'equals'],
  ['startsWith', 'starts with'],
  ['endsWith', 'ends with'],
  ['notContains', 'does not contain'],
]

function modeOf(filter: Filter | null, column: Column): Mode {
  if (filter?.op === 'in' || filter?.op === 'notIn') return 'pick'
  if (filter?.op === 'text') return 'text'
  if (filter?.op === 'range') return 'range'
  if (filter?.op === 'dateRange') return 'dates'
  return column.kind === 'number' ? 'range' : column.kind === 'date' || column.kind === 'datetime' ? 'dates' : 'pick'
}

export function FilterEditor({ column, filter, onChange, loadDistinct }: Props) {
  const [mode, setMode] = useState<Mode>(() => modeOf(filter, column))
  const [distinct, setDistinct] = useState<DistinctValues | null>(null)
  const [failed, setFailed] = useState<string | null>(null)
  const [find, setFind] = useState('')

  useEffect(() => {
    if (mode !== 'pick' || distinct) return
    let live = true
    loadDistinct().then((result) => live && setDistinct(result), (error: unknown) => live && setFailed(error instanceof Error ? error.message : String(error)))
    return () => {
      live = false
    }
  }, [mode, distinct, loadDistinct])

  const modes = useMemo(() => {
    const list: Array<[Mode, string]> = [['pick', 'Values']]
    if (column.kind === 'number') list.push(['range', 'Range'])
    if (column.kind === 'date' || column.kind === 'datetime') list.push(['dates', 'Dates'])
    list.push(['text', 'Text'])
    return list
  }, [column.kind])

  const picked = filter?.op === 'in' ? new Set(filter.values) : null
  const toggle = (value: CellScalar) => {
    if (!distinct) return
    const all = distinct.values.map((entry) => entry.value)
    const next = new Set(picked ?? all)
    if (next.has(value)) next.delete(value)
    else next.add(value)
    // Everything ticked is the same as no filter.
    onChange(next.size === all.length ? null : { column: column.name, op: 'in', values: all.filter((entry) => next.has(entry)) })
  }
  const shown = distinct?.values.filter((entry) => !find || keyLabel(entry.value, undefined).toLowerCase().includes(find.toLowerCase())) ?? []

  return (
    <div className="sd-filter">
      <div className="sd-seg" role="tablist">
        {modes.map(([id, label]) => (
          <button key={id} type="button" role="tab" aria-selected={mode === id} className={mode === id ? 'is-on' : ''} onClick={() => setMode(id)}>{label}</button>
        ))}
      </div>

      {mode === 'pick' && (
        failed ? <p className="sd-note sd-note--error">{failed}</p>
          : !distinct ? <p className="sd-note">Loading values…</p>
            : !distinct.complete ? <p className="sd-note">This column has too many different values for a list. Use Text{column.kind === 'number' ? ' or Range' : ''} instead.</p>
              : (
                <>
                  {distinct.values.length > 12 && <input className="sd-input" aria-label="Find a value" placeholder="Find a value" value={find} onChange={(event) => setFind(event.target.value)} />}
                  <div className="sd-filter__actions">
                    <button type="button" className="sd-link" onClick={() => onChange(null)}>Select all</button>
                    <button type="button" className="sd-link" onClick={() => onChange({ column: column.name, op: 'in', values: [] })}>Clear</button>
                  </div>
                  <ul className="sd-picklist">
                    {shown.map((entry) => (
                      <li key={String(entry.value)}>
                        <label>
                          <input type="checkbox" checked={picked ? picked.has(entry.value) : true} onChange={() => toggle(entry.value)} />
                          <span className="sd-picklist__label">{keyLabel(entry.value, undefined)}</span>
                          <span className="sd-picklist__count">{entry.count.toLocaleString('en-US')}</span>
                        </label>
                      </li>
                    ))}
                  </ul>
                </>
              )
      )}

      {mode === 'text' && (
        <div className="sd-filter__row">
          <select
            className="sd-input"
            aria-label="Text test"
            value={filter?.op === 'text' ? filter.match : 'contains'}
            onChange={(event) => onChange({ column: column.name, op: 'text', match: event.target.value as TextOp, text: filter?.op === 'text' ? filter.text : '' })}
          >
            {TEXT_OPS.map(([id, label]) => <option key={id} value={id}>{label}</option>)}
          </select>
          <input
            className="sd-input"
            aria-label="Text to match"
            placeholder="text"
            value={filter?.op === 'text' ? filter.text : ''}
            onChange={(event) => onChange(event.target.value === '' ? null : { column: column.name, op: 'text', match: filter?.op === 'text' ? filter.match : 'contains', text: event.target.value })}
          />
        </div>
      )}

      {mode === 'range' && (
        <div className="sd-filter__row">
          {(['min', 'max'] as const).map((bound) => (
            <input
              key={bound}
              className="sd-input"
              type="number"
              aria-label={bound === 'min' ? 'At least' : 'At most'}
              placeholder={bound === 'min' ? 'at least' : 'at most'}
              value={filter?.op === 'range' && typeof filter[bound] === 'number' ? String(filter[bound]) : ''}
              onChange={(event) => {
                const current = filter?.op === 'range' ? filter : { column: column.name, op: 'range' as const }
                const next = { ...current, [bound]: event.target.value === '' ? null : Number(event.target.value) }
                onChange(typeof next.min !== 'number' && typeof next.max !== 'number' ? null : next)
              }}
            />
          ))}
        </div>
      )}

      {mode === 'dates' && (
        <div className="sd-filter__row">
          {(['from', 'to'] as const).map((bound) => (
            <input
              key={bound}
              className="sd-input"
              type="date"
              aria-label={bound === 'from' ? 'From date' : 'To date'}
              value={filter?.op === 'dateRange' ? filter[bound] ?? '' : ''}
              onChange={(event) => {
                const current = filter?.op === 'dateRange' ? filter : { column: column.name, op: 'dateRange' as const }
                const next = { ...current, [bound]: event.target.value || null }
                onChange(!next.from && !next.to ? null : next)
              }}
            />
          ))}
        </div>
      )}

      {filter && <button type="button" className="sd-link" onClick={() => onChange(null)}>Remove this filter</button>}
    </div>
  )
}
