/**
 * The Watch Window side panel: one row per watched cell, updated after every
 * recalculation. Double-click (or Enter) goes to the cell.
 */
import { type KeyboardEvent, useMemo, useState, useSyncExternalStore } from 'react'
import { getController } from '../current'
import { Button } from './common'

export function WatchPanel() {
  const controller = getController()
  const watch = controller?.watch
  const version = useSyncExternalStore(watch?.subscribe ?? (() => () => {}), watch?.getVersion ?? (() => 0))
  const [selected, setSelected] = useState<Set<string>>(new Set())
  // Reading every watched cell is the cost of this panel; do it once per change, not per render.
  // eslint-disable-next-line react-hooks/exhaustive-deps
  const rows = useMemo(() => watch?.rows() ?? [], [watch, version])
  if (!watch) return null

  const pick = (key: string, extend: boolean) => {
    setSelected((before) => {
      if (!extend) return new Set([key])
      const next = new Set(before)
      if (next.has(key)) next.delete(key)
      else next.add(key)
      return next
    })
  }
  const remove = () => {
    watch.remove([...selected])
    setSelected(new Set())
  }
  const keyDown = (event: KeyboardEvent, key: string, index: number) => {
    const row = rows[index]
    if (event.key === 'Enter') watch.goTo(row.cell)
    else if (event.key === 'Delete' || event.key === 'Backspace') watch.remove(selected.has(key) ? [...selected] : [key])
    else if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
      const next = rows[index + (event.key === 'ArrowDown' ? 1 : -1)]
      if (next) {
        setSelected(new Set([next.key]))
        const sibling = (event.currentTarget as HTMLElement)[event.key === 'ArrowDown' ? 'nextElementSibling' : 'previousElementSibling'] as HTMLElement | null
        sibling?.focus()
      }
    } else return
    event.preventDefault()
    event.stopPropagation()
  }

  return (
    <div className="au-watch" onKeyDown={(event) => event.stopPropagation()}>
      <div className="au-watch__bar">
        <Button onClick={() => watch.add()} title="Watch the selected cells">Add Watch</Button>
        <Button onClick={remove} disabled={!selected.size}>Delete Watch</Button>
      </div>
      <div className="au-table-wrap">
        <table className="au-table" aria-label="Watched cells">
          <thead>
            <tr><th>Book</th><th>Sheet</th><th>Name</th><th>Cell</th><th>Value</th><th>Formula</th></tr>
          </thead>
          <tbody>
            {rows.length === 0 && (
              <tr className="au-table__empty"><td colSpan={6}>Select the cells to keep an eye on and choose Add Watch.</td></tr>
            )}
            {rows.map((row, index) => (
              <tr
                key={row.key}
                tabIndex={0}
                aria-selected={selected.has(row.key)}
                onClick={(event) => pick(row.key, event.metaKey || event.ctrlKey || event.shiftKey)}
                onDoubleClick={() => watch.goTo(row.cell)}
                onKeyDown={(event) => keyDown(event, row.key, index)}
              >
                <td title={row.workbook}>{row.workbook}</td>
                <td title={row.sheet}>{row.sheet}</td>
                <td title={row.name}>{row.name}</td>
                <td>{row.address}</td>
                <td title={row.value}>{row.value}</td>
                <td title={row.formula}>{row.formula}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  )
}
