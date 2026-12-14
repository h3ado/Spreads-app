/**
 * Clean by example / Add column from examples: a side area of the Query Editor with
 * the first rows of the preview and an editable Result column. Typed results are
 * examples; the other rows show (in grey) what the synthesised steps give them. The
 * steps are listed in words and added to the query as ordinary steps on Accept.
 * Everything from the data is rendered as text.
 */
import { useEffect, useRef } from 'react'
import type { CellScalar, Column } from '../../data/model'
import { isoDate, isoDateTime } from '../../data/model'
import { BY_EXAMPLE_ROWS, type QueryEditor } from '../editor'

function show(value: CellScalar | undefined, column: Column | undefined): string {
  if (value === null || value === undefined) return ''
  if (column?.kind === 'date' && typeof value === 'number') return isoDate(value)
  if (column?.kind === 'datetime' && typeof value === 'number') return isoDateTime(value)
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  return String(value)
}

export function ByExamplePanel({ editor }: { editor: QueryEditor }) {
  const state = editor.state.byExample!
  const inputs = useRef<Array<HTMLInputElement | null>>([])
  const first = useRef<HTMLInputElement | null>(null)

  useEffect(() => {
    first.current?.focus()
  }, [state.mode, state.sources.join('\u0000')])

  const rows = state.rows.slice(0, BY_EXAMPLE_ROWS)
  const sourceColumns = state.sources.map((name) => state.columns.find((c) => c.name === name)).filter((c): c is Column => !!c)
  const sourceIndex = sourceColumns.map((c) => state.columns.indexOf(c))
  const result = state.result
  const best = result?.best ?? null
  const ambiguousRow = result?.ambiguous?.row ?? -1
  const exampleCount = Object.keys(state.examples).length
  const problem = editor.byExampleProblem()
  const title = state.mode === 'replace' ? `Clean by example: ${state.sources[0] ?? ''}` : 'Add column from examples'

  let status: string
  let tone: 'info' | 'warn' | 'error' = 'info'
  if (state.pending) status = 'Working…'
  else if (!exampleCount) status = 'Type the result you want in two or three rows; the other rows fill in grey.'
  else if (!best) {
    status = result?.reason ?? 'No suggestion yet.'
    tone = 'error'
  } else if (result?.ambiguous) {
    const values = result.ambiguous.values.map((v) => (v === null ? '(blank)' : `"${v}"`))
    status = `Ambiguous — give one more example. Row ${result.ambiguous.row + 1} could be ${values[0]} or ${values[1]}.`
    tone = 'warn'
  } else {
    const blanks = best.outputs.slice(0, state.rows.length).filter((v, r) => (v === null || v === '') && !(r in state.examples)).length
    status = `Fills ${state.rows.length.toLocaleString()} row${state.rows.length === 1 ? '' : 's'}${blanks ? `; ${blanks.toLocaleString()} left blank` : ''}.`
  }

  const move = (row: number, by: number) => {
    const next = inputs.current[row + by]
    if (next) {
      next.focus()
      next.select()
    }
  }

  return (
    <aside className="qe-bx" aria-label={title} onKeyDown={(e) => e.stopPropagation()}>
      <div className="qe-bx__head">
        <h3 className="qe-bx__title">{title}</h3>
        <span className="qe-grow" />
        <button type="button" className="qe-icon" onClick={() => editor.closeByExample()} aria-label="Cancel clean by example" title="Cancel (Esc)">×</button>
      </div>

      {state.mode === 'add' && (
        <div className="qe-bx__settings">
          <label className="qe-field">
            <span>New column name</span>
            <input value={state.target} onChange={(e) => editor.setByExampleTarget(e.target.value)} />
          </label>
          <fieldset className="qe-bx__sources">
            <legend>From columns</legend>
            {state.columns.map((c) => (
              <label key={c.name} className="qe-inline">
                <input
                  type="checkbox"
                  checked={state.sources.includes(c.name)}
                  onChange={(e) => editor.setByExampleSources(e.target.checked ? [...state.sources, c.name] : state.sources.filter((s) => s !== c.name))}
                />
                {c.name}
              </label>
            ))}
          </fieldset>
        </div>
      )}

      <div className={`qe-bx__status qe-bx__status--${tone}`} role="status" aria-live="polite">
        <span>{status}</span>
        {result?.ambiguous && !state.pending && <button type="button" onClick={() => move(result.ambiguous!.row, 0)}>Go to row {result.ambiguous.row + 1}</button>}
      </div>

      <div className="qe-bx__grid">
        <table>
          <thead>
            <tr>
              <th scope="col" className="qe-rownum">#</th>
              {sourceColumns.map((c) => <th scope="col" key={c.name}>{c.name}</th>)}
              <th scope="col" className="qe-bx__out">{state.mode === 'add' ? state.target || 'Result' : 'Result'}</th>
            </tr>
          </thead>
          <tbody>
            {rows.map((row, r) => {
              const typed = state.examples[r]
              const predicted = best ? best.outputs[r] : undefined
              const differs = r === ambiguousRow
              return (
                <tr key={r} className={`${typed !== undefined ? 'qe-bx__row--example' : ''}${differs ? ' qe-bx__row--ambiguous' : ''}`}>
                  <td className="qe-rownum">{r + 1}</td>
                  {sourceIndex.map((i, k) => <td key={k} className={row[i] === null ? 'qe-null' : ''}>{row[i] === null ? 'null' : show(row[i], state.columns[i])}</td>)}
                  <td className="qe-bx__out">
                    <input
                      ref={(el) => {
                        inputs.current[r] = el
                        if (r === 0) first.current = el
                      }}
                      value={typed ?? ''}
                      placeholder={predicted === undefined ? '' : predicted === null || predicted === '' ? '(blank)' : predicted}
                      aria-label={`Result for row ${r + 1}${predicted && typed === undefined ? `, suggested ${predicted}` : ''}`}
                      aria-invalid={differs || undefined}
                      onChange={(e) => editor.setExample(r, e.target.value)}
                      onKeyDown={(e) => {
                        if (e.key === 'Enter' || e.key === 'ArrowDown') {
                          e.preventDefault()
                          move(r, 1)
                        } else if (e.key === 'ArrowUp') {
                          e.preventDefault()
                          move(r, -1)
                        } else if (e.key === 'Escape') {
                          e.preventDefault()
                          editor.closeByExample()
                        }
                      }}
                    />
                  </td>
                </tr>
              )
            })}
          </tbody>
        </table>
        {state.rows.length > rows.length && <div className="qe-muted qe-bx__more">Showing the first {rows.length} of {state.rows.length.toLocaleString()} preview rows; the steps apply to every row.</div>}
      </div>

      <section className="qe-bx__steps" aria-label="Proposed steps">
        <h4>Proposed steps</h4>
        {best ? (
          <>
            <p className="qe-bx__summary">{best.description}</p>
            <ol>{best.stepWords.map((words, i) => <li key={i}>{words}</li>)}</ol>
          </>
        ) : <p className="qe-muted">None yet.</p>}
      </section>

      <div className="qe-bx__foot">
        <span className="qe-grow" />
        <button type="button" onClick={() => editor.closeByExample()}>Cancel</button>
        <button type="button" className="qe-primary" disabled={!!problem || state.pending} title={problem ?? 'Add these steps to the query'} onClick={() => void editor.acceptByExample()}>Accept</button>
      </div>
    </aside>
  )
}
