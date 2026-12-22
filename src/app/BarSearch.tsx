/**
 * The title bar's Search field, as in Excel: type, and a short list of matching commands drops
 * down under the field (suggested actions and Find when the field is empty). Arrow keys and Enter
 * work; "All commands…" opens the full command search. The list is the command palette's own
 * (src/workbook/palette.ts), read when the field opens.
 */
import { useEffect, useMemo, useRef, useState } from 'react'
import { fuzzyFilter } from '../workbook/fuzzy'
import { getWorkbookActions } from '../workbook/current'
import { QuickIcon } from './quick-icons'

interface Item { id: string; title: string; detail?: string; shortcut?: string | null; run(): void }

/** Shown before anything is typed, in this order, when the app has them. */
const SUGGESTED = [/^freeze panes/i, /header.*footer/i, /^insert row/i, /^remove duplicates/i, /^record macro/i]
const FIND = [/^find & replace$|^find$/i, /^replace/i]

const MAC = typeof navigator !== 'undefined' && /mac/i.test(navigator.platform || navigator.userAgent)

export default function BarSearch() {
  const [query, setQuery] = useState('')
  const [open, setOpen] = useState(false)
  const [active, setActive] = useState(0)
  const [all, setAll] = useState<Item[]>([])
  const rootRef = useRef<HTMLDivElement>(null)
  const inputRef = useRef<HTMLInputElement>(null)

  useEffect(() => {
    if (open) setAll((getWorkbookActions()?.paletteItems() ?? []).filter((item) => item.kind !== 'Function'))
  }, [open])
  useEffect(() => {
    if (!open) return
    const onDown = (event: MouseEvent) => {
      if (!rootRef.current?.contains(event.target as Node)) setOpen(false)
    }
    document.addEventListener('mousedown', onDown, true)
    return () => document.removeEventListener('mousedown', onDown, true)
  }, [open])

  // Excel's shortcut: ⌘⌃U on a Mac (Alt+Q elsewhere) puts the cursor in Search.
  useEffect(() => {
    const onKey = (event: KeyboardEvent) => {
      const mac = event.metaKey && event.ctrlKey && !event.altKey && event.code === 'KeyU'
      const other = event.altKey && !event.metaKey && !event.ctrlKey && event.code === 'KeyQ'
      if (!mac && !other) return
      event.preventDefault()
      event.stopPropagation()
      inputRef.current?.focus()
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [])

  const groups = useMemo(() => {
    const text = query.trim()
    if (text) {
      // Names first: a title that starts with the words, then one that contains them, then loose
      // matches on the title, and only then on where the command lives.
      const q = text.toLowerCase()
      const starts = all.filter((item) => item.title.toLowerCase().startsWith(q))
      const holds = all.filter((item) => !item.title.toLowerCase().startsWith(q) && item.title.toLowerCase().includes(q))
      const ranked = [...starts, ...holds, ...fuzzyFilter(all, text, (item) => item.title, 9), ...fuzzyFilter(all, text, (item) => `${item.title} ${item.detail ?? ''}`, 9)]
      return [{ title: 'Actions', items: [...new Map(ranked.map((item) => [item.id, item])).values()].slice(0, 9) }]
    }
    const pick = (patterns: RegExp[]) => patterns.map((re) => all.find((item) => re.test(item.title))).filter((item): item is Item => !!item)
    return [{ title: 'Suggested actions', items: pick(SUGGESTED) }, { title: 'Find and replace', items: pick(FIND) }].filter((group) => group.items.length)
  }, [all, query])
  const flat = groups.flatMap((group) => group.items)
  useEffect(() => setActive(0), [query, open])

  const close = () => {
    setOpen(false)
    setQuery('')
    inputRef.current?.blur()
  }
  const run = (item: Item | undefined) => {
    if (!item) return
    close()
    // Let the list close and focus return before the command opens its own UI.
    setTimeout(() => item.run(), 0)
  }
  const openAll = () => {
    close()
    setTimeout(() => getWorkbookActions()?.openPalette(), 0)
  }

  let index = -1
  return (
    <div ref={rootRef} className={`app-bar__searchbox${open || query ? ' app-bar__searchbox--open' : ''}`} onMouseDown={(event) => { if (event.target !== inputRef.current && !(event.target as Element).closest('.app-bar__search-list')) { event.preventDefault(); inputRef.current?.focus() } }}>
      <QuickIcon.Search />
      <input
        ref={inputRef}
        type="text"
        role="combobox"
        aria-label="Search commands"
        aria-expanded={open}
        aria-controls="app-bar-search-list"
        aria-autocomplete="list"
        placeholder={MAC ? 'Search (Cmd + Ctrl + U)' : 'Search (Alt + Q)'}
        title={`Search every command (${MAC ? '⌘⌃U' : 'Alt+Q'})`}
        value={query}
        onFocus={() => setOpen(true)}
        onChange={(event) => { setQuery(event.target.value); setOpen(true) }}
        onKeyDown={(event) => {
          if (event.key === 'ArrowDown') { event.preventDefault(); setActive((i) => Math.min(flat.length - 1, i + 1)) }
          else if (event.key === 'ArrowUp') { event.preventDefault(); setActive((i) => Math.max(0, i - 1)) }
          else if (event.key === 'Enter') { event.preventDefault(); run(flat[active]) }
          else if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); close() }
        }}
      />
      {open && (
        <div id="app-bar-search-list" className="app-bar__popup app-bar__search-list" role="listbox" aria-label="Search results">
          {groups.map((group) => (
            <div key={group.title} role="group" aria-label={group.title}>
              <p className="app-bar__quick-title">{group.title}</p>
              {group.items.map((item) => {
                index += 1
                const at = index
                return (
                  <button key={item.id} type="button" role="option" aria-selected={at === active} className={`app-bar__search-item${at === active ? ' app-bar__search-item--on' : ''}`} onMouseEnter={() => setActive(at)} onMouseDown={(event) => event.preventDefault()} onClick={() => run(item)}>
                    <span className="app-bar__search-name">{item.title}</span>
                    {item.detail && <span className="app-bar__search-detail">{item.detail}</span>}
                  </button>
                )
              })}
            </div>
          ))}
          {!flat.length && <p className="app-bar__quick-title">Nothing matches “{query.trim()}”</p>}
          <button type="button" className="app-bar__search-item app-bar__search-all" onMouseDown={(event) => event.preventDefault()} onClick={openAll}>All commands and functions…</button>
        </div>
      )}
    </div>
  )
}
