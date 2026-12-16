/**
 * Data › Get Data › Merge Queries… / Append Queries…: choose the first query or table, then a
 * new query starting from it opens in the Query Editor with the merge or append form (Merge as
 * New / Append as New, so no existing query changes).
 */
import { useEffect, useRef, useState } from 'react'
import { useEscapeToClose } from '../../app/use-escape'
import { combineAsNew, combineTargets } from '../combine'
import type { QueryController } from '../controller'
import type { CombineTarget } from './StepForm'

export function CombineDialog({ controller, kind, onClose }: { controller: QueryController; kind: 'merge' | 'append'; onClose(): void }) {
  const [targets, setTargets] = useState<CombineTarget[] | null>(null)
  const [first, setFirst] = useState('')
  const select = useRef<HTMLSelectElement>(null)
  useEscapeToClose(onClose, true)

  useEffect(() => {
    let live = true
    void combineTargets(controller).then((t) => {
      if (!live) return
      setTargets(t)
      setFirst(t[0]?.ref ?? '')
    }, () => live && setTargets([]))
    return () => {
      live = false
    }
  }, [controller])
  useEffect(() => select.current?.focus(), [targets])

  const title = kind === 'merge' ? 'Merge Queries' : 'Append Queries'
  const groups = [...new Set((targets ?? []).map((t) => t.group))]
  return (
    <div className="qe-overlay" onMouseDown={onClose}>
      <div className="qe-modal" role="dialog" aria-modal="true" aria-label={title} onMouseDown={(e) => e.stopPropagation()}>
        <form className="qe-form" onSubmit={(e) => {
          e.preventDefault()
          if (!first) return
          onClose()
          combineAsNew(controller, kind, first)
        }}>
          <h3>{title}</h3>
          <div className="qe-form__body">
            <p className="qe-hint">
              {kind === 'merge'
                ? 'A new query starts from the first table and joins a second one on matching columns. The tables themselves do not change.'
                : 'A new query starts from the first table and adds the rows of the others below it. The tables themselves do not change.'}
            </p>
            {targets === null && <span className="qe-muted">Loading the queries and tables…</span>}
            {targets?.length === 0 && <span className="qe-error">There are no queries or tables to combine yet. Make a query (Data › From Table/Range) or import a data table first.</span>}
            {targets && targets.length > 0 && (
              <label className="qe-field">
                <span>First query or table</span>
                <select ref={select} value={first} onChange={(e) => setFirst(e.target.value)}>
                  {groups.map((group) => (
                    <optgroup key={group} label={group}>
                      {targets.filter((t) => t.group === group).map((t) => <option key={t.ref} value={t.ref}>{t.name}</option>)}
                    </optgroup>
                  ))}
                </select>
              </label>
            )}
          </div>
          <div className="qe-form__buttons">
            <button type="button" onClick={onClose}>Cancel</button>
            <button type="submit" className="qe-primary" disabled={!first}>Next…</button>
          </div>
        </form>
      </div>
    </div>
  )
}
