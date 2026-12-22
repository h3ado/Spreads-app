import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState, type KeyboardEvent, type RefObject } from 'react'
import { AppLogo, BarIcon, Svg } from '../bar-icons'
import { useExitRef } from '../motion'
import type { DesktopHomeBridge, DesktopHomeFile, DesktopWelcomeBridge, OpenedFile } from '../files'
import { GENERAL_TEMPLATES } from '../../workbook/templates/general'
import { openTemplate } from '../../workbook/templates/feature'
import { fileKind, fileTone, formatModified, formatSize, nextRow, visibleEntries, type HomeEntry, type HomeSort, type HomeTab } from './model'
import { allowWebFolder, chooseWebFolder, forgetWebRecent, loadWebHome, readWebEntry, webFileAccess, webFolderAccess, type WebHome } from './web-store'
import { onColorSchemeChange, resolvedColorScheme, setDarkMode } from '../theme'
import './home.css'

/**
 * The Home page: every workbook the user has, in one place over the workbook (the file bar stays).
 * Like Excel's start screen: a green rail (Home, New, Open, Settings; Back to workbook), a greeting,
 * a row of New tiles (blank workbook and templates as thumbnails), then the recent files and the files
 * in the Spreads folder (Recent / Spreads folder / All), searchable and sortable.
 *
 * Desktop: the lists come from the shell (electron/home.cjs over `desktop.home`), which checks
 * every path the page sends back. Browser: IndexedDB keeps file and folder handles
 * (./web-store.ts). Shown at start (App.tsx) and from the file bar's Home button; Esc or "Back to
 * workbook" closes it and gives focus back to the Home button.
 */
export interface HomeActions {
  /** A new blank workbook (asks about unsaved changes); false if the user kept the current one. */
  newWorkbook(): boolean
  /** The Open dialog (Home closes first). */
  open(): void
  /** The template gallery (Home closes first). */
  moreTemplates(): void
  /** Spreads › Settings… (desktop). */
  settings?(): void
  /**
   * Opens a file from a list: the shell asks about unsaved changes, then calls `read`, then opens
   * the file the usual way (import report for non-native files). False if nothing was opened.
   */
  openFile(read: () => Promise<OpenedFile | null>): Promise<boolean>
}

interface Loaded {
  recent: HomeEntry[]
  folder: { name: string; display: string; permission: 'granted' | 'denied' | 'prompt' } | null
  folderFiles: HomeEntry[]
  error?: 'missing' | 'denied' | 'failed'
  note?: string
  web?: WebHome
}

const RECURSIVE_KEY = 'spreads.home.subfolders'
const readRecursive = () => {
  try {
    return localStorage.getItem(RECURSIVE_KEY) === '1'
  } catch {
    return false
  }
}

const TABS: Array<{ id: HomeTab; label: string }> = [
  { id: 'all', label: 'All' },
  { id: 'recent', label: 'Recent' },
  { id: 'folder', label: 'Spreads folder' },
]

/** "Good morning" / "Good afternoon" / "Good evening", as Excel's start screen greets. */
export function greeting(now: Date): string {
  const hour = now.getHours()
  return hour < 12 ? 'Good morning' : hour < 18 ? 'Good afternoon' : 'Good evening'
}

/** The templates shown on Home (the gallery has the rest). */
const SHORT_TEMPLATES = GENERAL_TEMPLATES.filter((t) => ['tutorial', 'budget', 'invoice', 'todo', 'gantt', 'functions'].includes(t.id))

const desktopEntry = (file: DesktopHomeFile, source: 'recent' | 'folder'): HomeEntry => ({
  key: file.path,
  name: file.name,
  ext: file.ext,
  folder: file.folder,
  modified: file.modified,
  size: file.size,
  exists: file.exists,
  canOpen: file.exists,
  recent: source === 'recent',
  inFolder: source === 'folder',
})

function FileIcon({ ext, exists }: { ext: string; exists: boolean }) {
  return (
    <span className="hm-file-icon" data-ext={ext}>
      <Svg tone={fileTone(ext, exists)}>
        <path d="M3.5 1.5h6l3 3v10h-9z" />
        <path d="M9.5 1.5v3h3" />
        {ext === 'csv' || ext === 'tsv' ? <path d="M5.5 8h5M5.5 10.5h5M5.5 13h3" strokeWidth={0.9} /> : <path d="M5.5 7.5h5v5h-5zM5.5 10h5M8 7.5v5" strokeWidth={0.9} />}
      </Svg>
    </span>
  )
}

const RevealIcon = () => <Svg tone="amber"><path d="M1.5 4h4l1.5 1.5h7.5v8h-13z" /><circle cx="8.5" cy="9.5" r="2" /><path d="M10 11l1.8 1.8" /></Svg>
const RemoveIcon = () => <Svg><path d="M4.5 4.5l7 7M11.5 4.5l-7 7" /></Svg>
const FolderIcon = () => <Svg tone="amber"><path d="M1.5 3.5h4l1.5 1.5h7.5v8.5h-13z" /></Svg>

export default function HomePage({ actions, desktopHome, desktopWelcome, showAtStart: initialShowAtStart, onShowAtStartChange, onClose, anchor, engineReady }: {
  actions: HomeActions
  /** The shell's Home channels (desktop app); the browser's storage otherwise. */
  desktopHome?: DesktopHomeBridge
  /** The shell's start-up channels (desktop app): Settings and the default app. */
  desktopWelcome?: DesktopWelcomeBridge
  showAtStart: boolean
  onShowAtStartChange(show: boolean): void
  /** `back`: the user went back to the workbook (focus returns to the Home button); `opened`: a document opened. */
  onClose(reason: 'back' | 'opened'): void
  /** The file bar: Home sits below it. */
  anchor: RefObject<HTMLElement | null>
  /** The grid has started (it may take focus as it starts; Home takes it back). */
  engineReady: boolean
}) {
  const root = useRef<HTMLElement>(null)
  // Fades out when closed, without holding up the close (src/app/motion.ts).
  const exitRef = useExitRef('fade', root)
  const firstAction = useRef<HTMLButtonElement>(null)
  const listRef = useRef<HTMLUListElement>(null)
  const [top, setTop] = useState(0)
  const [tab, setTab] = useState<HomeTab>('all')
  const [query, setQuery] = useState('')
  const [sort, setSort] = useState<HomeSort>('modified')
  const [recursive, setRecursive] = useState(readRecursive)
  const [loaded, setLoaded] = useState<Loaded | null>(null)
  const [message, setMessage] = useState<{ kind: 'info' | 'error'; text: string } | null>(null)
  const [active, setActive] = useState(0)
  const [showAtStart, setShowAtStart] = useState(initialShowAtStart)
  const [defaultResult, setDefaultResult] = useState<{ ok: boolean; text: string } | null>(null)
  const [busy, setBusy] = useState(false)
  /** The Dark mode switch on the rail: follows the theme wherever it is changed (Settings, the system). */
  const [dark, setDark] = useState(() => resolvedColorScheme() === 'dark')
  useEffect(() => onColorSchemeChange(() => setDark(resolvedColorScheme() === 'dark')), [])
  /** Browser only: the API key instructions (the desktop app opens its Settings window instead). */
  const [keysOpen, setKeysOpen] = useState(false)
  const desktop = !!desktopHome
  const fileAccess = desktop || webFileAccess()
  const folderAccess = desktop || webFolderAccess()

  // At the top while the file bar is hidden for Home (App.tsx), below it if a bar is ever shown.
  useLayoutEffect(() => {
    const bar = anchor.current
    const place = () => {
      const anchor = bar
      if (!anchor || anchor.dataset.hidden === 'true') return setTop(0)
      const box = anchor.getBoundingClientRect()
      setTop(box.height > 0 ? Math.max(0, box.bottom - (root.current?.offsetParent?.getBoundingClientRect().top ?? 0)) : 0)
    }
    place()
    const observer = typeof ResizeObserver === 'function' && bar ? new ResizeObserver(place) : null
    if (bar) observer?.observe(bar)
    window.addEventListener('resize', place)
    return () => {
      observer?.disconnect()
      window.removeEventListener('resize', place)
    }
  }, [anchor])

  // Focus on New when Home opens, and again if the grid took it while starting.
  useEffect(() => {
    firstAction.current?.focus({ preventScroll: true })
  }, [])
  useEffect(() => {
    if (engineReady && root.current && !root.current.contains(document.activeElement)) firstAction.current?.focus({ preventScroll: true })
  }, [engineReady])

  const load = useCallback(async () => {
    try {
      if (desktopHome) {
        const answer = await desktopHome.list({ recursive })
        if (!answer) return setLoaded({ recent: [], folder: null, folderFiles: [], error: 'failed' })
        setLoaded({
          recent: answer.recent.map((f) => desktopEntry(f, 'recent')),
          folder: answer.folder ? { name: answer.folder.name, display: answer.folder.display, permission: 'granted' } : null,
          folderFiles: answer.folderFiles.map((f) => desktopEntry(f, 'folder')),
          error: answer.error,
          note: answer.note,
        })
      } else {
        const web = await loadWebHome(recursive)
        setLoaded({ recent: web.recent, folder: web.folder ? { ...web.folder, display: web.folder.name } : null, folderFiles: web.folderFiles, error: web.error, note: web.note, web })
      }
    } catch (error) {
      setLoaded({ recent: [], folder: null, folderFiles: [], error: 'failed' })
      setMessage({ kind: 'error', text: `Could not read your files: ${error instanceof Error ? error.message : String(error)}` })
    }
  }, [desktopHome, recursive])
  useEffect(() => {
    void load()
  }, [load])

  const entries = useMemo(() => (loaded ? visibleEntries(tab, loaded.recent, loaded.folderFiles, query, sort) : []), [loaded, tab, query, sort])
  useEffect(() => setActive((a) => Math.min(a, Math.max(0, entries.length - 1))), [entries.length])

  const back = () => onClose('back')

  const onRootKeyDown = (event: KeyboardEvent<HTMLElement>) => {
    if (event.key !== 'Escape' || event.defaultPrevented) return
    // Esc in a search with text clears it first.
    if (event.target instanceof HTMLInputElement && event.target.type === 'search' && event.target.value) return
    event.preventDefault()
    back()
  }
  // Esc with focus outside Home (the file bar) also goes back.
  useEffect(() => {
    const onKey = (event: globalThis.KeyboardEvent) => {
      if (event.key !== 'Escape' || event.defaultPrevented || root.current?.contains(event.target as Node)) return
      if (document.querySelector('[role="dialog"][aria-modal="true"], [role="menu"]')) return
      back()
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  })

  const openEntry = async (entry: HomeEntry) => {
    if (!entry.exists) {
      setMessage({ kind: 'error', text: `“${entry.name}” was moved or deleted. Remove it from the list, or open it from its new place with Open….` })
      return
    }
    if (!entry.canOpen) {
      setMessage({ kind: 'info', text: `This browser cannot reopen “${entry.name}” by itself. Use Open… to pick it again.` })
      return
    }
    setMessage(null)
    const read = async (): Promise<OpenedFile | null> => {
      if (desktopHome) {
        const file = await desktopHome.open({ path: entry.key })
        if (!file) throw new Error('The file is no longer in your recent files or your Spreads folder.')
        return { name: file.name, bytes: new Uint8Array(file.data), ref: { kind: 'desktop', path: file.path } }
      }
      const handle = loaded?.web?.handles.get(entry.key)
      if (!handle) return null
      const file = await readWebEntry(handle)
      if (!file) throw new Error('The browser did not allow reading the file.')
      return file
    }
    try {
      if (await actions.openFile(read)) onClose('opened')
    } catch (error) {
      setMessage({ kind: 'error', text: `Could not open “${entry.name}”: ${error instanceof Error ? error.message : String(error)}` })
      void load()
    }
  }

  const reveal = async (entry: HomeEntry) => {
    if (!desktopHome) return
    if (!(await desktopHome.reveal({ path: entry.key }))) setMessage({ kind: 'error', text: `“${entry.name}” could not be shown in Finder.` })
  }

  const forget = async (entry: HomeEntry) => {
    try {
      if (desktopHome) await desktopHome.forget({ path: entry.key })
      else {
        const id = loaded?.web?.recentIds.get(entry.key)
        if (id) await forgetWebRecent(id)
      }
      setMessage({ kind: 'info', text: `Removed “${entry.name}” from the recent list. The file itself is unchanged.` })
    } catch {
      setMessage({ kind: 'error', text: 'The recent list could not be changed.' })
    }
    await load()
    // Keep focus in the list.
    requestAnimationFrame(() => listRef.current?.querySelector<HTMLButtonElement>('.hm-row__open[tabindex="0"]')?.focus())
  }

  const chooseFolder = async () => {
    setMessage(null)
    try {
      const chosen = desktopHome ? await desktopHome.chooseFolder() : await chooseWebFolder()
      if (!chosen) return
      setTab('folder')
      await load()
    } catch (error) {
      setMessage({ kind: 'error', text: `Could not use that folder: ${error instanceof Error ? error.message : String(error)}` })
    }
  }

  const allowAgain = async () => {
    if (await allowWebFolder()) await load()
    else setMessage({ kind: 'error', text: 'The browser did not allow reading the folder. Choose it again to give permission.' })
  }

  const makeDefault = async () => {
    if (!desktopWelcome) return
    setBusy(true)
    setDefaultResult(null)
    try {
      const result = await desktopWelcome.makeDefault()
      setDefaultResult(result ? { ok: result.ok || !!result.cancelled, text: result.message } : { ok: false, text: 'That did not work.' })
    } catch {
      setDefaultResult({ ok: false, text: 'That did not work.' })
    } finally {
      setBusy(false)
    }
  }

  /** Arrow keys, Home/End and Page keys move between rows; Enter (a button's own) opens. */
  const onListKeyDown = (event: KeyboardEvent<HTMLUListElement>) => {
    const rows = [...(listRef.current?.querySelectorAll<HTMLButtonElement>('.hm-row__open') ?? [])]
    const at = rows.findIndex((row) => row.closest('li')?.contains(document.activeElement))
    if (at < 0) return
    const next = nextRow(event.key, at, rows.length)
    if (next === null) return
    event.preventDefault()
    setActive(next)
    rows[next]?.focus()
  }
  /** Tabs: arrow keys move between them (and select). */
  const onTabsKeyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    if (event.key !== 'ArrowRight' && event.key !== 'ArrowLeft') return
    event.preventDefault()
    const at = TABS.findIndex((t) => t.id === tab)
    const next = TABS[(at + (event.key === 'ArrowRight' ? 1 : TABS.length - 1)) % TABS.length]
    setTab(next.id)
    document.getElementById(`hm-tab-${next.id}`)?.focus()
  }

  const folderLine = () => {
    if (!folderAccess) return <p className="hm-muted">This browser cannot open folders. Chrome and Edge can, and so can the Spreads desktop app.</p>
    if (!loaded?.folder) {
      return (
        <>
          <span className="hm-muted">Pick one folder for your workbooks, such as Documents/Spreads. Home lists every workbook in it, and Save As starts there.</span>
          <button type="button" className="hm-button" onClick={() => void chooseFolder()}><FolderIcon />Choose folder…</button>
        </>
      )
    }
    return (
      <>
        <span className="hm-folder__name"><FolderIcon /><span><span className="hm-sr">Spreads folder: </span>{loaded.folder.display}</span></span>
        <button type="button" className="hm-button" onClick={() => void chooseFolder()}>Change…</button>
        <label className="hm-check">
          <input
            type="checkbox"
            checked={recursive}
            onChange={(event) => {
              setRecursive(event.target.checked)
              try {
                localStorage.setItem(RECURSIVE_KEY, event.target.checked ? '1' : '0')
              } catch {
                // Not kept.
              }
            }}
          />
          Include subfolders
        </label>
      </>
    )
  }

  const emptyState = () => {
    if (!loaded) return <p className="hm-empty">Loading your files…</p>
    if (query && entries.length === 0) return <p className="hm-empty">No files match “{query}”.</p>
    const folder = loaded.folder
    const folderProblem = folder && (tab === 'folder' || tab === 'all') ? (
      folder.permission !== 'granted' ? (
        <div className="hm-notice" role="note">
          <p>The browser needs your permission again to read “{folder.name}”.</p>
          <button type="button" className="hm-button hm-button--primary" onClick={() => void allowAgain()}>Allow again</button>
        </div>
      ) : loaded.error === 'missing' ? (
        <div className="hm-notice hm-notice--error" role="note">
          <p>{folder.display} was moved or deleted.</p>
          <button type="button" className="hm-button" onClick={() => void chooseFolder()}>Choose folder…</button>
        </div>
      ) : loaded.error ? (
        <div className="hm-notice hm-notice--error" role="note">
          <p>{loaded.error === 'denied' ? `Spreads is not allowed to read ${folder.display}.` : `${folder.display} could not be read.`}</p>
          <button type="button" className="hm-button" onClick={() => void chooseFolder()}>Choose folder…</button>
        </div>
      ) : null
    ) : null
    if (entries.length) return folderProblem
    if (folderProblem) return folderProblem
    if (tab === 'folder' && !folder) return <p className="hm-empty">Choose a Spreads folder above to see every workbook in it.</p>
    if (tab === 'folder' && folder) return <p className="hm-empty">No workbooks in {folder.display} yet; Save As puts new ones there.</p>
    if (tab === 'recent' || !folder) return <p className="hm-empty">No recent files yet. Workbooks you open or save appear here.</p>
    return <p className="hm-empty">No recent files, and no workbooks in {folder.display} yet; Save As puts new ones there.</p>
  }

  const now = Date.now()

  return (
    <section ref={exitRef} className="hm" style={{ top }} aria-labelledby="hm-title" data-testid="home" onKeyDown={onRootKeyDown}>
      <nav className="hm-rail" aria-label="Home">
        <div className="hm-rail__brand">
          <AppLogo size={30} grid />
          <span className="hm-rail__name">Spreads</span>
        </div>
        <span className="hm-rail__item hm-rail__item--on" aria-current="page"><BarIcon.Home /><span>Home</span></span>
        <button type="button" className="hm-rail__item" onClick={() => { if (actions.newWorkbook()) onClose('opened') }}><BarIcon.New /><span>New</span></button>
        <button type="button" className="hm-rail__item" onClick={() => { onClose('opened'); actions.open() }}><BarIcon.Open /><span>Open</span></button>
        <button
          type="button"
          className={`hm-rail__item${keysOpen ? ' hm-rail__item--on' : ''}`}
          title="Settings: dark mode, Home at start and API keys"
          aria-expanded={keysOpen}
          onClick={() => setKeysOpen((open) => !open)}
        >
          <BarIcon.Settings /><span>Settings &amp; API keys</span>
        </button>
        <div className="hm-rail__foot">
          <button type="button" className="hm-rail__back" onClick={back}>Back to workbook</button>
        </div>
      </nav>

      <div className="hm-main">
        <h1 id="hm-title" className="hm-sr">Home</h1>
        {keysOpen && (
          <section className="hm-keys" aria-labelledby="hm-keys-title">
            <h2 className="hm-heading" id="hm-keys-title">Settings &amp; API keys</h2>
            <div className="hm-keys__switches">
              <label className="hm-check hm-check--switch" title="Switch between your light theme and your dark theme">
                <input type="checkbox" role="switch" checked={dark} onChange={(event) => setDarkMode(event.target.checked)} />
                Dark mode
              </label>
              <label className="hm-check hm-check--switch">
                <input
                  type="checkbox"
                  checked={showAtStart}
                  onChange={(event) => {
                    setShowAtStart(event.target.checked)
                    onShowAtStartChange(event.target.checked)
                  }}
                />
                Show Home at start
              </label>
            </div>
            {desktopWelcome && (
              <div className="hm-default">
                <button type="button" className="hm-link" disabled={busy} onClick={() => void makeDefault()}>Make Spreads the default app for .sheet files</button>
                <p className={`hm-small${defaultResult && !defaultResult.ok ? ' hm-error' : ''}`} role="status" aria-live="polite">{busy ? 'Waiting for your answer…' : defaultResult?.text ?? ''}</p>
              </div>
            )}
            <h3 className="hm-keys__sub">API keys</h3>
            {actions.settings ? (
              <>
                <p>{desktopWelcome
                  ? 'Your Claude and market data keys, and the name sent to the SEC, are kept in your Mac\u2019s Keychain. Enter them in Spreads › Settings….'
                  : 'Enter your Claude and market data keys, and the name sent to the SEC, in Settings. They are saved on this computer and never shown again.'}</p>
                <button type="button" className="hm-button" onClick={() => actions.settings?.()}>Open Settings…</button>
              </>
            ) : (
              <>
                <p>The browser version reads keys from the app&apos;s server, never from this page. Put them in <code>.env.local</code> in the project folder, then restart <code>npm run dev</code> (or <code>npm run serve</code>):</p>
                <pre className="hm-keys__env" tabIndex={0} aria-label="Example .env.local">{'ANTHROPIC_API_KEY=your-claude-key\nMARKET_PROVIDER=fmp\nMARKET_API_KEY=your-market-data-key\nSEC_USER_AGENT=Spreads/1.0 you@example.com'}</pre>
                <p>For Claude you can run <code>ant auth login</code> in a terminal instead of adding a key. In the Spreads desktop app, keys are kept in your Mac&apos;s Keychain.</p>
              </>
            )}
            <button type="button" className="hm-button hm-keys__done" onClick={() => setKeysOpen(false)}>Done</button>
          </section>
        )}
        <p className="hm-greeting" aria-hidden="true">{greeting(new Date())}</p>
        <section className="hm-new" aria-labelledby="hm-new-title">
          <h2 className="hm-heading" id="hm-new-title">New</h2>
          <ul className="hm-tiles">
            <li>
              <button ref={firstAction} type="button" className="hm-tile" onClick={() => { if (actions.newWorkbook()) onClose('opened') }}>
                <span className="hm-thumb hm-thumb--blank" aria-hidden="true" />
                <span className="hm-tile__name">New blank workbook</span>
              </button>
            </li>
            {SHORT_TEMPLATES.map((template) => (
              <li key={template.id}>
                <button
                  type="button"
                  className="hm-tile"
                  title={template.description}
                  onClick={() => void openTemplate({ ...template, group: 'General' }).then((opened) => { if (opened) onClose('opened') })}
                >
                  <span className={`hm-thumb hm-thumb--${template.id}`} aria-hidden="true"><span /><span /><span /></span>
                  <span className="hm-tile__name">{template.title}</span>
                </button>
              </li>
            ))}
          </ul>
          <button type="button" className="hm-more" onClick={() => { onClose('opened'); actions.moreTemplates() }}>More templates…</button>
        </section>
        <h2 className="hm-heading" id="hm-files">Your files</h2>
        <div className="hm-toolbar">
          <div className="hm-tabs" role="tablist" aria-label="Which files" onKeyDown={onTabsKeyDown}>
            {TABS.map((t) => (
              <button
                key={t.id}
                id={`hm-tab-${t.id}`}
                type="button"
                role="tab"
                aria-selected={tab === t.id}
                aria-controls="hm-panel"
                tabIndex={tab === t.id ? 0 : -1}
                className="hm-tab"
                onClick={() => setTab(t.id)}
              >
                {t.label}
              </button>
            ))}
          </div>
          <input
            type="search"
            className="hm-search"
            placeholder="Search by name"
            aria-label="Search files by name"
            value={query}
            onChange={(event) => setQuery(event.target.value)}
            onKeyDown={(event) => {
              if (event.key === 'Escape' && query) {
                event.preventDefault()
                setQuery('')
              } else if (event.key === 'ArrowDown' && entries.length) {
                event.preventDefault()
                setActive(0)
                listRef.current?.querySelector<HTMLButtonElement>('.hm-row__open')?.focus()
              }
            }}
          />
          <label className="hm-sort">
            Sort by
            <select value={sort} onChange={(event) => setSort(event.target.value as HomeSort)}>
              <option value="modified">Last modified</option>
              <option value="name">Name</option>
            </select>
          </label>
        </div>
        <div className="hm-folder" aria-label="Spreads folder" role="group">{folderLine()}</div>
        {(message || loaded?.note || (!fileAccess && tab !== 'folder')) && (
          <div className="hm-messages">
            {message && <p className={message.kind === 'error' ? 'hm-error' : 'hm-muted'} role={message.kind === 'error' ? 'alert' : 'status'}>{message.text}</p>}
            {loaded?.note && <p className="hm-muted">{loaded.note}</p>}
            {!fileAccess && tab !== 'folder' && <p className="hm-muted">This browser cannot reopen files by itself: Home lists their names, and Open… picks them again.</p>}
          </div>
        )}
        <div id="hm-panel" role="tabpanel" aria-labelledby={`hm-tab-${tab}`} className="hm-panel">
          {emptyState()}
          {entries.length > 0 && (
            <>
              <div className="hm-cols" aria-hidden="true">
                <span>Name</span><span>Folder</span><span>Modified</span><span>Size</span>
              </div>
              <ul ref={listRef} className="hm-list" aria-label={`${TABS.find((t) => t.id === tab)?.label} files (${entries.length})`} onKeyDown={onListKeyDown}>
                {entries.map((entry, i) => {
                  const unavailable = !entry.exists || !entry.canOpen
                  return (
                    <li key={entry.key} className={`hm-row${entry.exists ? '' : ' hm-row--missing'}`}>
                      <button
                        type="button"
                        className="hm-row__open"
                        tabIndex={i === active ? 0 : -1}
                        aria-disabled={unavailable || undefined}
                        title={!entry.exists ? 'Moved or deleted' : !entry.canOpen ? 'This browser cannot reopen it: use Open…' : `Open ${entry.name}`}
                        onFocus={() => setActive(i)}
                        onClick={() => void openEntry(entry)}
                      >
                        <FileIcon ext={entry.ext} exists={entry.exists} />
                        <span className="hm-row__name">
                          {entry.name}
                          <span className="hm-sr">, {fileKind(entry.ext)}{entry.exists ? '' : ', moved or deleted'}</span>
                        </span>
                        <span className="hm-row__folder">{entry.folder}</span>
                        <span className="hm-row__modified">{entry.exists ? formatModified(entry.modified, now) : 'Moved or deleted'}</span>
                        <span className="hm-row__size">{formatSize(entry.size)}</span>
                      </button>
                      <span className="hm-row__tools">
                        {desktop && entry.exists && (
                          <button type="button" className="hm-icon-button" tabIndex={i === active ? 0 : -1} aria-label={`Show ${entry.name} in Finder`} title="Show in Finder" onClick={() => void reveal(entry)}>
                            <RevealIcon />
                          </button>
                        )}
                        {entry.recent && !entry.exists && (
                          <button type="button" className="hm-button hm-button--small" tabIndex={i === active ? 0 : -1} aria-label={`Remove from list: ${entry.name}`} onClick={() => void forget(entry)}>
                            Remove from list
                          </button>
                        )}
                        {entry.recent && entry.exists && (
                          <button type="button" className="hm-icon-button" tabIndex={i === active ? 0 : -1} aria-label={`Remove from list: ${entry.name}`} title="Remove from list (the file is not deleted)" onClick={() => void forget(entry)}>
                            <RemoveIcon />
                          </button>
                        )}
                      </span>
                    </li>
                  )
                })}
              </ul>
            </>
          )}
        </div>
      </div>
    </section>
  )
}
