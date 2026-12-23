/** The title bar Search's dropdown: which commands match, best first, with the ribbon's icons (lazy; see BarSearch.tsx). */
import { type RefObject, useEffect, useMemo, useState } from 'react'
import { icon, loadAllArt } from '../icons'
import { getWorkbookActions } from '../workbook/current'
import { fuzzyFilter } from '../workbook/fuzzy'
import type { PaletteItem } from '../workbook/palette'

/** Shown before anything is typed, in this order, when the app has them. */
const SUGGESTED = [/^freeze panes$/i, /header.*footer/i, /^insert (sheet )?rows?/i, /^remove duplicates/i, /^record macro/i]
const FIND = [/^find…?$|^find & replace$/i, /^replace/i]
const LIMIT = 9

/** The app's own actions carry no ribbon icon; these are the file bar's. */
const APP_ICONS: Array<[RegExp, string]> = [
  [/^new workbook/i, 'file-new'], [/^open…/i, 'file-open'], [/^save as…/i, 'file-save-as'], [/^save$/i, 'file-save'], [/template/i, 'file-template'],
  [/^export/i, 'file-export'], [/^print/i, 'file-print'], [/^version/i, 'file-history'], [/^keyboard/i, 'KeyboardIcon'], [/^install/i, 'file-install'], [/^appearance/i, 'file-customise'],
]

/**
 * Names first: a title that starts with the words (the shortest first, so "wrap" gives Wrap Text before
 * Wrap Text: Clip), then one that contains them, then titles whose place in the ribbon has every word.
 * Loose matches (letters in order, for a slip of the finger) only when there is nothing better.
 */
export function rankItems<T extends { id: string; title: string; detail?: string }>(all: T[], query: string): T[] {
  const q = query.trim().toLowerCase()
  const words = q.split(/\s+/)
  const starts = all.filter((item) => item.title.toLowerCase().startsWith(q)).sort((a, b) => a.title.length - b.title.length)
  const holds = all.filter((item) => item.title.toLowerCase().includes(q))
  const placed = all.filter((item) => words.every((word) => `${item.title} ${item.detail ?? ''}`.toLowerCase().includes(word)))
  const ranked = [...new Set([...starts, ...holds, ...placed])]
  return (ranked.length ? ranked : fuzzyFilter(all, q, (item) => item.title, LIMIT)).slice(0, LIMIT)
}

interface Props {
  query: string
  active: number
  onActive(index: number): void
  /** Filled with the results in the order shown. */
  shown: RefObject<PaletteItem[]>
  onRun(item: PaletteItem): void
  onOpenAll(): void
}

export default function BarSearchList({ query, active, onActive, shown, onRun, onOpenAll }: Props) {
  const all = useMemo(() => (getWorkbookActions()?.paletteItems() ?? []).filter((item) => item.kind !== 'Function'), [])
  const [, drawn] = useState(false)
  // The other tabs' drawings come a moment after start-up.
  useEffect(() => void loadAllArt().then(() => drawn(true), () => undefined), [])

  const groups = useMemo(() => {
    if (query.trim()) return [{ title: 'Actions', items: rankItems(all, query) }]
    const pick = (patterns: RegExp[]) => patterns.map((re) => all.find((item) => re.test(item.title))).filter((item): item is PaletteItem => !!item)
    return [{ title: 'Suggested actions', items: pick(SUGGESTED) }, { title: 'Find and replace', items: pick(FIND) }].filter((group) => group.items.length)
  }, [all, query])
  const flat = useMemo(() => groups.flatMap((group) => group.items), [groups])
  useEffect(() => {
    shown.current = flat
    return () => { shown.current = [] }
  }, [flat, shown])

  let index = -1
  return (
    <div id="app-bar-search-list" className="app-bar__popup app-bar__search-list" role="listbox" aria-label="Search results">
      {groups.map((group) => (
        <div key={group.title} role="group" aria-label={group.title}>
          <p className="app-bar__quick-title">{group.title}</p>
          {group.items.map((item) => {
            index += 1
            const at = index
            const name = item.icon ?? APP_ICONS.find(([re]) => item.kind === 'App' && re.test(item.title))?.[1]
            return (
              <button key={item.id} type="button" role="option" aria-selected={at === active} className={`app-bar__search-item${at === active ? ' app-bar__search-item--on' : ''}`} onMouseEnter={() => onActive(at)} onMouseDown={(event) => event.preventDefault()} onClick={() => onRun(item)}>
                <span className="app-bar__search-icon" aria-hidden="true">{name ? icon(name, 16) : null}</span>
                <span className="app-bar__search-name">{item.title}</span>
                {item.detail && <span className="app-bar__search-detail">{item.detail}</span>}
              </button>
            )
          })}
        </div>
      ))}
      {!flat.length && <p className="app-bar__quick-title">Nothing matches “{query.trim()}”</p>}
      <button type="button" className="app-bar__search-item app-bar__search-all" onMouseDown={(event) => event.preventDefault()} onClick={onOpenAll}>All commands and functions…</button>
    </div>
  )
}
