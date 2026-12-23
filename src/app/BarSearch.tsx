/**
 * The title bar's Search field, as in Excel: type, and a short list of matching commands drops
 * down under the field (suggested actions and Find when the field is empty). Arrow keys and Enter
 * work; "All commands…" opens the full command search. The list is the command palette's own
 * (src/workbook/palette.ts), read when the field opens; the dropdown is ./BarSearchList.tsx.
 */
import { lazy, Suspense, useEffect, useRef, useState } from 'react'
import { getWorkbookActions } from '../workbook/current'
import type { PaletteItem } from '../workbook/palette'
import { QuickIcon } from './quick-icons'

/** The dropdown: read when the field is first opened. */
const BarSearchList = lazy(() => import('./BarSearchList'))

const MAC = typeof navigator !== 'undefined' && /mac/i.test(navigator.platform || navigator.userAgent)

export default function BarSearch() {
  const [query, setQuery] = useState('')
  const [open, setOpen] = useState(false)
  const [active, setActive] = useState(0)
  /** The results on show, in order, for Enter. */
  const shown = useRef<PaletteItem[]>([])
  const rootRef = useRef<HTMLDivElement>(null)
  const inputRef = useRef<HTMLInputElement>(null)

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

  useEffect(() => setActive(0), [query, open])

  const close = () => {
    setOpen(false)
    setQuery('')
    inputRef.current?.blur()
  }
  const run = (item: PaletteItem | undefined) => {
    if (!item) return
    close()
    // Let the list close and focus return before the command opens its own UI.
    setTimeout(() => item.run(), 0)
  }
  const openAll = () => {
    close()
    setTimeout(() => getWorkbookActions()?.openPalette(), 0)
  }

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
          if (event.key === 'ArrowDown') { event.preventDefault(); setActive((i) => Math.min(shown.current.length - 1, i + 1)) }
          else if (event.key === 'ArrowUp') { event.preventDefault(); setActive((i) => Math.max(0, i - 1)) }
          else if (event.key === 'Enter') { event.preventDefault(); run(shown.current[active]) }
          else if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); close() }
        }}
      />
      {open && (
        <Suspense fallback={null}>
          <BarSearchList query={query} active={active} onActive={setActive} shown={shown} onRun={run} onOpenAll={openAll} />
        </Suspense>
      )}
    </div>
  )
}
