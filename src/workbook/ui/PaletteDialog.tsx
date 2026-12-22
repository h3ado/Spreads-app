import { useEffect, useMemo, useRef, useState } from 'react'
import { fuzzyFilter } from '../fuzzy'
import type { PaletteItem } from '../palette'
import { isWorking, macKeys, STATUS_LABELS } from '../shortcuts'
import type { DialogProps } from './common'
import { Dialog } from './common'

export function PaletteDialog({ services }: DialogProps) {
  const { controller } = services
  const [query, setQuery] = useState('')
  const [active, setActive] = useState(0)
  const [recent, setRecent] = useState<PaletteItem[]>([])
  const base = useMemo(() => services.paletteItems(), [services])
  const listRef = useRef<HTMLDivElement>(null)
  useEffect(() => {
    void services.recentDocuments().then((docs) => setRecent(docs.map((doc) => ({
      id: `recent:${doc.id}`,
      kind: 'Recent',
      title: `Open recent: ${doc.name}`,
      detail: `last version ${new Date(doc.savedAt).toLocaleString()}`,
      run: () => void services.versions.openAsCopy(doc.id, doc.name),
    }))))
  }, [services])
  const items = useMemo(() => {
    const all = [...base, ...recent]
    // Without a query, functions would swamp the list: show commands and actions first.
    if (!query.trim()) return all.filter((item) => item.kind !== 'Function').slice(0, 200)
    return fuzzyFilter(all, query, (item) => `${item.title} ${item.detail ?? ''}`, 120)
  }, [base, recent, query])
  useEffect(() => setActive(0), [query])
  useEffect(() => {
    listRef.current?.querySelector<HTMLElement>(`[data-index="${active}"]`)?.scrollIntoView({ block: 'nearest' })
  }, [active])
  const run = (item: PaletteItem | undefined) => {
    if (!item) return
    controller.close()
    // Let the palette close and focus return before the command opens its own UI.
    setTimeout(() => item.run(), 0)
  }
  return (
    <Dialog title="Command Palette" onClose={() => controller.close()} className="wb-palette">
      <input
        data-autofocus
        placeholder="Type a command, sheet, name or function…"
        value={query}
        aria-label="Search commands"
        aria-controls="wb-palette-list"
        aria-activedescendant={items[active] ? `wb-palette-${active}` : undefined}
        onChange={(event) => setQuery(event.target.value)}
        onKeyDown={(event) => {
          if (event.key === 'ArrowDown') {
            event.preventDefault()
            setActive((i) => Math.min(items.length - 1, i + 1))
          } else if (event.key === 'ArrowUp') {
            event.preventDefault()
            setActive((i) => Math.max(0, i - 1))
          } else if (event.key === 'PageDown') {
            event.preventDefault()
            setActive((i) => Math.min(items.length - 1, i + 10))
          } else if (event.key === 'PageUp') {
            event.preventDefault()
            setActive((i) => Math.max(0, i - 10))
          } else if (event.key === 'Enter') {
            event.preventDefault()
            run(items[active])
          }
        }}
      />
      <div ref={listRef} id="wb-palette-list" className="wb-palette__list" role="listbox">
        {!items.length && <div className="wb-muted" style={{ padding: 10 }}>Nothing matches.</div>}
        {items.map((item, i) => (
          <div key={`${item.id}-${i}`} id={`wb-palette-${i}`} data-index={i} role="option" aria-selected={i === active} className={`wb-palette__item${i === active ? ' wb-palette__item--active' : ''}`} onMouseMove={() => setActive(i)} onClick={() => run(item)}>
            <span className="wb-palette__kind">{item.kind}</span>
            <span>
              {item.title}
              {item.detail && <div className="wb-palette__path">{item.detail}</div>}
            </span>
            {item.shortcut && <span className="wb-kbd">{item.shortcut}</span>}
          </div>
        ))}
      </div>
    </Dialog>
  )
}

export function ShortcutsDialog({ services }: DialogProps) {
  const { controller } = services
  const rows = useMemo(() => services.shortcutRows(), [services])
  const [filter, setFilter] = useState('')
  const mac = typeof navigator !== 'undefined' && /Mac|iPhone|iPad/.test(navigator.platform)
  const shown = filter ? fuzzyFilter(rows, filter, (row) => `${row.action} ${row.keys} ${macKeys(row)}`, 500) : rows
  const working = rows.filter((row) => isWorking(row.status)).length
  const categories = [...new Set(shown.map((row) => row.category))]
  return (
    <Dialog title="Keyboard Shortcuts" onClose={() => controller.close()}>
      <div className="wb-row" style={{ marginBottom: 8 }}>
        <input data-autofocus aria-label="Filter shortcuts" placeholder="Filter" value={filter} onChange={(event) => setFilter(event.target.value)} className="wb-list__grow" />
        <span className="wb-muted">{working} of {rows.length} Excel shortcuts work here</span>
      </div>
      <div style={{ minWidth: 'min(700px, 82vw)' }}>
        {categories.map((category) => (
          <section key={category}>
            <div className="wb-section-title">{category}</div>
            <table className="wb-table" style={{ width: '100%' }}>
              <tbody>
                {shown.filter((row) => row.category === category).map((row, i) => (
                  <tr key={`${row.keys}-${i}`}>
                    <td style={{ width: '38%' }}>{row.action}</td>
                    <td style={{ width: '22%' }}><span className="wb-kbd" style={{ marginLeft: 0 }}>{mac ? macKeys(row) : row.keys}</span></td>
                    <td className={isWorking(row.status) ? 'wb-status--ok' : 'wb-status--no'} title={row.note}>{STATUS_LABELS[row.status]}{row.note ? ` — ${row.note}` : ''}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </section>
        ))}
      </div>
    </Dialog>
  )
}
