import type { IWorkbookData } from '@univerjs/presets'
import { appLocale } from './locale'
import { getQuickAccess, type QuickAccessId, subscribeQuickAccess, toggleQuickAccess } from './quick-access'
import { QuickIcon } from './quick-icons'
import BarSearch from './BarSearch'
import { lazy, Suspense, useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import { fillDataSheets } from '../bigsheet/export-hook'
import { baseName, decodeFile, encodeFile, type ExportFormat, FileReport, formatOf, PasswordRequiredError, WrongPasswordError } from '../io'
import { ParquetDialog, type ParquetChoices } from '../io/ui/ParquetDialog'
import { PasswordDialog } from '../io/ui/PasswordDialog'
import { EncryptDialog } from '../io/ui/EncryptDialog'
import { type FileReportView, ReportPanel } from '../io/ui/ReportPanel'
import { getCollab } from '../collab/current'
import { CollabBar } from '../collab/ui/CollabUI'
import { getPrintActions } from '../print/current'
import { getPresentActions } from '../present/sources'
import { startFormulaWorker } from '../univer/formula-worker'
import type { SpreadsheetEngine } from '../univer/setup'
import { getWorkbookActions } from '../workbook/current'
import { emitDocumentEvent, setAppActions, setDocumentOpener } from './documents'
import { type ExportChoice, liveTables, parquetChoices } from './formats'
import { desktop, openDesktopSettings, openFile, RenameError, renameFile, saveFile, saveFileAs, type FileRef, type OpenedFile } from './files'
import { RenameDialog } from './RenameDialog'
import { isOnline, OFFLINE_SUMMARY, onConnectivityChange, SERVER_RESTARTED_EVENT } from './offline'
import { applyUpdate, handleLaunchedFiles, installAvailable, onInstallAvailability, onServiceWorkerChange, promptInstall, registerServiceWorkerWhenIdle, updateAvailable } from './pwa'
import { AppLogo, BarIcon } from './bar-icons'
import { AutoHideBar } from './auto-hide'
import { getUiSettings, onOpenCustomise, subscribeUiSettings } from './ui-settings'
import { diagnostics, noteHandledError } from '../diagnostics'
import { onOpenReportDialog, openReportDialog, type ReportTab } from '../diagnostics/open'
import { onOpenBackupDialog, openBackupDialog, type BackupTab } from '../backup/open'
import { getBackupStatus, reconnectBackup, subscribeBackupStatus } from '../backup/settings'
import { openAlertsDialog, subscribeUnseenAlerts, unseenAlerts } from '../alerts/status'
import { type Provenance, provenanceOf, setProvenance } from '../security/provenance'
import { getBranchChip, openBranchesFromChip, subscribeBranchChip } from '../branches/current'
import { getCircularityChip, openCircularityFromChip, subscribeCircularityChip } from '../finance/circularity/current'
import { sanitizeWorkbookStyles } from '../security/css-color'
import { sanitizeDrawingSources } from '../security/urls'
import { getLayout, subscribeLayout } from '../phone/layout'
import type { PhoneExport } from '../phone/ui/PhoneShell'
import { MenuItem } from './menu-item'
import { setWebHomeAtStart, webHomeAtStartSetting, webShowsHomeAtStart } from './home/start'

// The Customise panel is its own chunk, loaded the first time it opens.
const CustomisePanel = lazy(() => import('./customise/CustomisePanel'))
// Help → Report a Problem / Error Log (src/diagnostics), likewise.
const ReportDialog = lazy(() => import('../diagnostics/ui/ReportDialog'))
// Help → Backup (src/backup), likewise.
const BackupDialog = lazy(() => import('../backup/ui/BackupDialog'))
// The Home page (all your files): shown at start and from the file bar's Home button, likewise.
const HomePage = lazy(() => import('./home/HomePage'))
// The phone layout (src/phone): its own chunk, loaded only when the phone layout is showing.
const PhoneShell = lazy(() => import('../phone/ui/PhoneShell'))

interface DocumentState {
  name: string
  /** Set once the document has a native file on disk that Save can write back to. */
  ref: FileRef | null
  dirty: boolean
  /** A shared workbook (src/collab): kept by the collaboration server, never "unsaved". */
  shared?: boolean
}

type Status = { kind: 'info' | 'error'; text: string } | null

const UNTITLED = 'Untitled'

/**
 * The grid (Univer and every feature) is a separate chunk. Its download starts as soon as this module runs,
 * so it arrives while the app bar paints (docs/performance.md).
 */
const gridModule = import('../univer/setup')
// The formula worker's bundle downloads and starts alongside it (src/univer/formula-worker.ts).
startFormulaWorker()

let resolveEngine: (engine: SpreadsheetEngine) => void = () => {}
/** Resolves once the grid has started (file opens and saves asked for earlier wait for it). */
const engineStarted = new Promise<SpreadsheetEngine>((resolve) => {
  resolveEngine = resolve
})

function blankWorkbook(): Partial<IWorkbookData> {
  return {
    name: UNTITLED,
    sheetOrder: ['sheet-1'],
    sheets: { 'sheet-1': { id: 'sheet-1', name: 'Sheet1', rowCount: 1000, columnCount: 702 } },
  }
}

/** The browser's recent files for Home (src/app/home/web-store.ts): kept after an open or a save. The desktop shell keeps its own. */
function rememberWebRecent(file: { name: string; ref: FileRef | null }): void {
  if (desktop) return
  const handle = file.ref?.kind === 'web' ? file.ref.handle : null
  void import('./home/web-store').then((m) => m.rememberWebRecent(file.name, handle), () => undefined)
}

export function App() {
  const containerRef = useRef<HTMLElement | null>(null)
  const engineRef = useRef<SpreadsheetEngine | null>(null)
  // The same engine as state, for the phone layout, which re-renders once the grid has started.
  const [engine, setEngine] = useState<SpreadsheetEngine | null>(null)
  const [gridElement, setGridElement] = useState<HTMLElement | null>(null)
  const [phoneBottom, setPhoneBottom] = useState<HTMLElement | null>(null)
  const layout = useSyncExternalStore(subscribeLayout, getLayout)
  const gridRef = useCallback((element: HTMLElement | null) => {
    containerRef.current = element
    setGridElement(element)
  }, [])
  const phone = layout === 'phone'
  // A workbook to show once the grid has started (asked for before it was ready: a file the OS opened with the app, New).
  // Set once the grid's first workbook is up: every later load (Open, New, a template, a file from the OS) closes Home.
  const bootedRef = useRef(false)
  const pendingLoadRef = useRef<[Partial<IWorkbookData>, Omit<DocumentState, 'dirty'>, Provenance, string | undefined] | null>(null)
  const dirtyListenerRef = useRef<{ dispose(): void } | null>(null)
  const [doc, setDoc] = useState<DocumentState>({ name: UNTITLED, ref: null, dirty: false })
  const [status, setStatus] = useState<Status>(null)
  const [exportOpen, setExportOpen] = useState(false)
  const [installable, setInstallable] = useState(installAvailable)
  // Offline: the file bar says so (src/app/offline.ts); a downloaded new version waits for "Reload" (src/app/pwa.ts).
  const [online, setOnline] = useState(isOnline)
  const [updateReady, setUpdateReady] = useState(updateAvailable)
  const [updateDismissed, setUpdateDismissed] = useState(false)
  const reloadingForUpdateRef = useRef(false)
  // What the last import or export could not carry over exactly.
  const [fileReport, setFileReport] = useState<FileReportView | null>(null)
  // An encrypted file waiting for its password (held only while the dialog is open).
  const [passwordRequest, setPasswordRequest] = useState<{ file: OpenedFile; error: string | null; busy?: boolean } | null>(null)
  /** File › Rename…: the dialog's state while it is open. */
  const [renameRequest, setRenameRequest] = useState<{ busy: boolean; error: string | null } | null>(null)
  /** Export › Excel workbook with password…: the dialog's state (never the password itself). */
  const [encryptRequest, setEncryptRequest] = useState<{ busy: boolean; error: string | null } | null>(null)
  // Export → Parquet: the dialog's choices while it is open.
  const [parquetRequest, setParquetRequest] = useState<{ choices: ParquetChoices; tables: Array<{ id: string; name: string; rows: number }>; busy: boolean; error: string | null } | null>(null)
  const docRef = useRef(doc)
  docRef.current = doc
  const settings = useSyncExternalStore(subscribeUiSettings, getUiSettings)
  const [customiseOpen, setCustomiseOpen] = useState(false)
  // The quick access toolbar (src/app/quick-access.ts): what is pinned to the bar, and the "…" menu.
  const pinned = useSyncExternalStore(subscribeQuickAccess, getQuickAccess)
  const on = (id: QuickAccessId) => pinned.includes(id)
  const [quickOpen, setQuickOpen] = useState(false)
  const [shareOpen, setShareOpen] = useState(false)
  const barMenuOpen = quickOpen || shareOpen || exportOpen
  useEffect(() => {
    if (!barMenuOpen) return
    // The bar's menus close on an outside click or Escape: pinning a command moves the "…" menu, and
    // one opened from the keyboard never sees the pointer leave.
    const close = () => {
      setQuickOpen(false)
      setShareOpen(false)
      setExportOpen(false)
    }
    const onDown = (event: MouseEvent) => {
      if (!(event.target as Element | null)?.closest?.('.app-bar__menu')?.querySelector('.app-bar__popup')) close()
    }
    const onKey = (event: KeyboardEvent) => {
      if (event.key !== 'Escape') return
      const popup = document.activeElement?.closest('.app-bar__popup')
      popup?.parentElement?.querySelector('button')?.focus()
      close()
    }
    document.addEventListener('mousedown', onDown, true)
    document.addEventListener('keydown', onKey, true)
    return () => {
      document.removeEventListener('mousedown', onDown, true)
      document.removeEventListener('keydown', onKey, true)
    }
  }, [barMenuOpen])
  // More on the bar than fits (every command pinned, a few notices): the words go first (app.css, data-tight).
  useLayoutEffect(() => {
    const bar = headerRef.current
    const end = bar?.querySelector('.app-bar__end')
    if (!bar || !end) return
    const fit = () => {
      delete bar.dataset.tight
      if (end.firstElementChild!.getBoundingClientRect().left < end.getBoundingClientRect().left - 1) bar.dataset.tight = 'true'
    }
    fit()
    window.addEventListener('resize', fit)
    return () => window.removeEventListener('resize', fit)
  })
  // "Show Home at start", for the Settings panel: the browser keeps it; the desktop shell answers.
  const [homeAtStart, setHomeAtStart] = useState(() => (desktop ? true : webHomeAtStartSetting()))
  const changeHomeAtStart = (show: boolean) => {
    setHomeAtStart(show)
    if (desktop?.welcome) void desktop.welcome.setShowAtStart(show)
    else setWebHomeAtStart(show)
  }
  const [reportTab, setReportTab] = useState<ReportTab | null>(null)
  const [backupTab, setBackupTab] = useState<BackupTab | null>(null)
  // The Home page: open with its "Show Home at start" box. The browser decides at start here; the desktop shell answers below.
  const [home, setHome] = useState<{ showAtStart: boolean } | null>(() => (!desktop && webShowsHomeAtStart() ? { showAtStart: webHomeAtStartSetting() } : null))
  const homeButtonRef = useRef<HTMLButtonElement>(null)
  // Backups to a folder: the file bar says so when the browser's permission lapsed or a backup failed.
  const backupStatus = useSyncExternalStore(subscribeBackupStatus, getBackupStatus)
  // Errors logged this session that nobody has told the user about (src/diagnostics).
  const problems = useSyncExternalStore(diagnostics.subscribe, diagnostics.sessionCount)
  // The workbook branch shown beside the name when it is not main (src/branches).
  const branchChip = useSyncExternalStore(subscribeBranchChip, getBranchChip)
  // Alerts that fired since the user last looked at the Alerts log (src/alerts).
  const alertsUnseen = useSyncExternalStore(subscribeUnseenAlerts, unseenAlerts)
  // Circular references: how the last calculation of the loops went (src/finance/circularity).
  const circularity = useSyncExternalStore(subscribeCircularityChip, getCircularityChip)
  const headerRef = useRef<HTMLElement>(null)
  const [barVisible, setBarVisible] = useState(true)
  const autoHideRef = useRef<AutoHideBar | null>(null)
  if (!autoHideRef.current) autoHideRef.current = new AutoHideBar(setBarVisible)

  const report = useCallback((kind: 'info' | 'error', text: string) => setStatus({ kind, text }), [])

  /**
   * Replaces the open workbook with new data. `provenance` says where it came from
   * (src/security/provenance.ts): only workbooks started here run their scripts and
   * =AI() formulas without asking first.
   */
  const loadWorkbook = useCallback(function loadWorkbook(data: Partial<IWorkbookData>, next: Omit<DocumentState, 'dirty'>, provenance: Provenance, unitId?: string): void {
    const engine = engineRef.current
    if (!engine) {
      pendingLoadRef.current = [data, next, provenance, unitId]
      return
    }
    const api = engine.univerAPI
    dirtyListenerRef.current?.dispose()
    const current = api.getActiveWorkbook()
    if (current) api.disposeUnit(current.getId())

    const id = unitId ?? `workbook-${Date.now()}`
    // Before creating it: features decide on WorkbookCreated whether to trust it.
    setProvenance(id, provenance)
    // Style colours from anywhere but this session reach HTML and CSS later: plain colours only.
    // Likewise pictures that would load from other sites (src/security/urls.ts).
    if (provenance !== 'new') {
      sanitizeWorkbookStyles(data)
      sanitizeDrawingSources(data)
    }
    const workbook = api.createWorkbook({ ...data, locale: appLocale(data), id, name: next.name })
    const workbookId = workbook.getId()
    dirtyListenerRef.current = api.addEvent(api.Event.CommandExecuted, ({ type, params, options }) => {
      // Mutations are the actual data changes; local-only ones are formula results, not user edits.
      if (type !== engine.CommandType.MUTATION || options?.onlyLocal) return
      // Any change to this workbook counts: cells, formatting, drawings, charts, validation rules.
      if ((params as { unitId?: string } | undefined)?.unitId !== workbookId) return
      // A shared workbook is saved by the collaboration server as it changes.
      if (docRef.current.shared) return
      if (!docRef.current.dirty) setDoc((d) => ({ ...d, dirty: true }))
    })
    setDoc({ ...next, dirty: false })
    docRef.current = { ...next, dirty: false }
    if (bootedRef.current) setHome(null)
    emitDocumentEvent({ type: 'loaded', name: next.name, shared: !!next.shared })
  }, [])

  // Boot the grid once, as soon as its chunk has arrived.
  useEffect(() => {
    const container = containerRef.current
    if (!container) return
    let engine: SpreadsheetEngine | null = null
    let stopped = false
    void gridModule.then(({ createSpreadsheet }) => {
      if (stopped) return
      engine = createSpreadsheet(container)
      engineRef.current = engine
      setEngine(engine)
      // Handle for automated tests and console debugging in development builds only, and for the start-up
      // timing test against the production build when the page is opened with ?perf (tests/e2e/perf.spec.ts).
      if (import.meta.env.DEV || new URLSearchParams(location.search).has('perf')) (window as unknown as { __sheet?: unknown }).__sheet = engine.univerAPI
      const pending = pendingLoadRef.current
      pendingLoadRef.current = null
      bootedRef.current = false
      if (pending) loadWorkbook(...pending)
      else loadWorkbook(blankWorkbook(), { name: UNTITLED, ref: null }, 'new')
      bootedRef.current = true
      resolveEngine(engine)
      // Offline support starts after the grid, when the page is idle.
      registerServiceWorkerWhenIdle()
    }, (error: unknown) => {
      console.error('The grid could not be loaded', error)
      setStatus({ kind: 'error', text: 'The spreadsheet could not be loaded. Reload the page to try again.' })
    })
    return () => {
      stopped = true
      dirtyListenerRef.current?.dispose()
      engine?.dispose()
      engineRef.current = null
      setEngine(null)
    }
  }, [loadWorkbook])

  const confirmDiscard = useCallback(() => {
    return !docRef.current.dirty || window.confirm('You have unsaved changes. Discard them?')
  }, [])

  /** Snapshot of the open workbook in the requested file format. */
  const snapshot = useCallback(async (format: ExportFormat, report?: FileReport, scope: 'active' | 'all' = 'all', password?: string): Promise<Uint8Array> => {
    await engineStarted
    const workbook = engineRef.current?.univerAPI.getActiveWorkbook()
    if (!workbook) throw new Error('No workbook is open.')
    await (workbook as { endEditingAsync?: (save?: boolean) => Promise<boolean> }).endEditingAsync?.(true)
    // Data sheets keep their rows in the database; formats that hold cells get them as values (src/bigsheet).
    return encodeFile(format, await fillDataSheets(format, workbook.save(), report, workbook.getActiveSheet()?.getSheetId()), {
      // Markdown and HTML are written from the cells as the grid shows them.
      tables: format === 'md' || format === 'html' ? await liveTables(engineRef.current!.univerAPI, scope) : undefined,
      activeSheetId: workbook.getActiveSheet()?.getSheetId(),
      resolveFormula: (sheetId, row, column) => workbook.getSheetBySheetId(sheetId)?.getRange(row, column).getFormula(),
      // Spill ranges and values live in the formula engine, not in the saved data; Excel and CSV export need them.
      spills: format === 'xlsx' || format === 'xlsm' || format === 'csv' ? (await import('../functions/spills')).readSpills(engineRef.current!.univerAPI, workbook.getId()) : undefined,
      report,
      // Encrypted .xlsx: used for this call only, never kept.
      password,
    })
  }, [])

  // Features (finance templates) open workbooks as new, unsaved documents through this.
  useEffect(() => {
    setDocumentOpener((data, name, status) => {
      if (!confirmDiscard()) return false
      // Templates, versions, backups and recovered work: stored data, not started here.
      loadWorkbook(data, { name, ref: null }, 'opened')
      setStatus({ kind: 'info', text: status ?? `New workbook from the ${name} template` })
      return true
    })
    return () => setDocumentOpener(null)
  }, [confirmDiscard, loadWorkbook])


  const handleNew = useCallback(() => {
    if (!confirmDiscard()) return
    loadWorkbook(blankWorkbook(), { name: UNTITLED, ref: null }, 'new')
    setStatus(null)
  }, [confirmDiscard, loadWorkbook])

  /** Decodes an opened file (with a password for encrypted workbooks) and shows it. */
  const openDecoded = useCallback(async (file: OpenedFile, password?: string) => {
    // A file the OS hands over at launch can arrive before the grid has started.
    await engineStarted
    const fileReport = new FileReport()
    // Data files with more rows than a sheet should hold open as a data sheet (src/bigsheet): rows stay in the database.
    if (/\.(csv|tsv|tab|txt|parquet|pq)$/i.test(file.name)) {
      try {
        const bigsheet = await import('../bigsheet/open')
        const candidate = await bigsheet.dataSheetCandidate(file.name, file.bytes)
        if (candidate.open) {
          loadWorkbook(blankWorkbook(), { name: baseName(file.name), ref: null }, 'file')
          const sheetId = await bigsheet.openBytesAsDataSheet(file.name, file.bytes)
          if (sheetId) report('info', `Opened ${file.name} as a data sheet (${candidate.rows.toLocaleString()} rows, kept in the database)`)
          return
        }
      } catch (error) {
        console.warn('Data sheet check failed; opening as cells', error)
      }
    }
    if (/\.parquet$/i.test(file.name)) {
      // Parquet goes through the data engine: the first rows as a sheet, a bigger file also as a data table.
      try {
        const parquet = await import('../io/parquet')
        const opened = await parquet.openParquet(baseName(file.name), file.bytes)
        loadWorkbook(opened.data, { name: baseName(file.name), ref: null }, 'file')
        report('info', `Imported ${file.name}`)
        if (opened.total > opened.shown) {
          const table = await parquet.importParquetAsTable(file.name, file.bytes)
          fileReport.approximated('Parquet', `The file has ${opened.total.toLocaleString()} rows: the first ${opened.shown.toLocaleString()} are in the sheet, and all of them are in the data table "${table.name}" (Data › Data tables)`)
        }
        fileReport.info('Parquet', `${opened.columns} column${opened.columns === 1 ? '' : 's'} read; dates and times keep their values with a date format`)
        setFileReport({ title: `Imported ${file.name}`, items: fileReport.items })
      } catch (error) {
        report('error', `Could not open the file: ${error instanceof Error ? error.message : String(error)}`)
      }
      return
    }
    try {
      const data = await decodeFile(file.name, file.bytes, { report: fileReport, password })
      setPasswordRequest(null)
      // Imported Excel and CSV files are never written back to: Save creates a native
      // file instead, so the original keeps anything this app cannot round-trip yet.
      const native = formatOf(file.name) === 'sheet'
      loadWorkbook(data, { name: baseName(file.name), ref: native ? file.ref : null }, 'file')
      report('info', native ? `Opened ${file.name}` : `Imported ${file.name}`)
      setFileReport(!native && !fileReport.isEmpty ? { title: `Imported ${file.name}`, items: fileReport.items } : null)
    } catch (error) {
      if (error instanceof PasswordRequiredError) setPasswordRequest({ file, error: null })
      else if (error instanceof WrongPasswordError) setPasswordRequest({ file, error: 'That password is not correct. Try again.' })
      else {
        setPasswordRequest(null)
        report('error', `Could not open the file: ${error instanceof Error ? error.message : String(error)}`)
      }
    }
  }, [loadWorkbook, report])

  const handleOpen = useCallback(async () => {
    if (!confirmDiscard()) return
    try {
      const file = await openFile()
      if (!file) return
      setFileReport(null)
      await openDecoded(file)
      rememberWebRecent(file)
    } catch (error) {
      report('error', `Could not open the file: ${error instanceof Error ? error.message : String(error)}`)
    }
  }, [confirmDiscard, openDecoded, report])

  /** Resolves true once the document is written (false if the user cancelled or it failed). */
  const handleSaveAs = useCallback(async (): Promise<boolean> => {
    try {
      const bytes = await snapshot('sheet')
      // A document without a file starts in the Spreads folder (Home). The desktop shell does this itself.
      const startIn = !desktop && !docRef.current.ref ? await import('./home/web-store').then((m) => m.webFolderHandle(), () => null) : null
      const saved = await saveFileAs(docRef.current.name, bytes, 'sheet', startIn ? { startIn } : {})
      if (!saved) return false
      if (!docRef.current.shared) rememberWebRecent(saved)
      setDoc((d) => ({ ...d, name: d.shared ? d.name : baseName(saved.name), ref: d.shared ? null : saved.ref, dirty: false }))
      emitDocumentEvent({ type: 'saved', name: baseName(saved.name) })
      report('info', `Saved ${saved.name}`)
      return true
    } catch (error) {
      report('error', `Could not save: ${error instanceof Error ? error.message : String(error)}`)
      return false
    }
  }, [report, snapshot])

  const openRename = useCallback(() => {
    if (docRef.current.shared) {
      report('error', 'A shared workbook keeps the name it was shared under.')
      return
    }
    setRenameRequest({ busy: false, error: null })
  }, [report])

  /** Renames the document's file in its folder, or only its name when it has no file yet. */
  const handleRename = useCallback(async (fileName: string) => {
    const ref = docRef.current.ref
    if (!ref) {
      setDoc((d) => ({ ...d, name: baseName(fileName) }))
      setRenameRequest(null)
      report('info', `Renamed to ${baseName(fileName)}`)
      return
    }
    setRenameRequest({ busy: true, error: null })
    try {
      const renamed = await renameFile(ref, fileName)
      setDoc((d) => ({ ...d, name: baseName(renamed.name), ref: renamed.ref }))
      setRenameRequest(null)
      report('info', `Renamed to ${renamed.name}`)
    } catch (error) {
      setRenameRequest({ busy: false, error: error instanceof RenameError ? error.message : `Could not rename: ${error instanceof Error ? error.message : String(error)}` })
    }
  }, [report])

  const handleSave = useCallback(async (): Promise<boolean> => {
    const ref = docRef.current.ref
    if (!ref) return handleSaveAs()
    try {
      await saveFile(ref, await snapshot('sheet'))
      setDoc((d) => ({ ...d, dirty: false }))
      emitDocumentEvent({ type: 'saved', name: docRef.current.name })
      report('info', 'Saved')
      return true
    } catch (error) {
      report('error', `Could not save: ${error instanceof Error ? error.message : String(error)}`)
      return false
    }
  }, [handleSaveAs, report, snapshot])

  const handleExport = useCallback(async (choice: ExportChoice) => {
    setExportOpen(false)
    if (choice === 'parquet') {
      const api = engineRef.current?.univerAPI
      if (!api) return
      try {
        const { dataTables } = await import('../io/parquet')
        setParquetRequest({ choices: await parquetChoices(api), tables: await dataTables(), busy: false, error: null })
      } catch (error) {
        report('error', `Could not export: ${error instanceof Error ? error.message : String(error)}`)
      }
      return
    }
    if (choice === 'xlsx-password') {
      setEncryptRequest({ busy: false, error: null })
      return
    }
    const format: ExportFormat = choice === 'md-all' ? 'md' : choice
    try {
      const exportReport = new FileReport()
      const bytes = await snapshot(format, exportReport, choice === 'md' ? 'active' : 'all')
      const saved = await saveFileAs(docRef.current.name, bytes, format)
      if (saved) {
        report('info', `Exported ${saved.name}`)
        setFileReport(exportReport.isEmpty ? null : { title: `Exported ${saved.name}`, items: exportReport.items })
      }
    } catch (error) {
      report('error', `Could not export: ${error instanceof Error ? error.message : String(error)}`)
    }
  }, [report, snapshot])

  /** Exports the workbook as an encrypted .xlsx. The password is passed through, never stored. */
  const exportEncrypted = useCallback(async (password: string) => {
    setEncryptRequest({ busy: true, error: null })
    try {
      const exportReport = new FileReport()
      const bytes = await snapshot('xlsx', exportReport, 'all', password)
      setEncryptRequest(null)
      const saved = await saveFileAs(docRef.current.name, bytes, 'xlsx')
      if (saved) {
        report('info', `Exported ${saved.name} (encrypted with a password)`)
        setFileReport({ title: `Exported ${saved.name}`, items: exportReport.items })
      }
    } catch (error) {
      setEncryptRequest({ busy: false, error: `Could not export: ${error instanceof Error ? error.message : String(error)}` })
    }
  }, [report, snapshot])

  /** Closes Home; going back to the workbook gives focus back to the Home button. */
  const closeHome = useCallback((reason: 'back' | 'opened') => {
    setHome(null)
    if (reason === 'back') requestAnimationFrame(() => homeButtonRef.current?.focus())
  }, [])
  const toggleHome = useCallback(() => {
    if (home) closeHome('back')
    else setHome({ showAtStart: desktop ? true : webHomeAtStartSetting() })
    // The desktop shell knows the box's state: ask it.
    if (!home && desktop?.welcome) void desktop.welcome.state().then((answer) => { if (answer) { setHomeAtStart(answer.showAtStart); setHome((h) => h && { showAtStart: answer.showAtStart }) } }, () => undefined)
  }, [closeHome, home])
  const homeActions = useMemo(() => ({
    newWorkbook: () => {
      // At start the empty Untitled workbook is already there: Home just closes.
      const d = docRef.current
      if (!d.dirty && !d.ref && d.name === UNTITLED && !d.shared) return true
      if (!confirmDiscard()) return false
      loadWorkbook(blankWorkbook(), { name: UNTITLED, ref: null }, 'new')
      setStatus(null)
      return true
    },
    open: () => void handleOpen(),
    moreTemplates: () => getWorkbookActions()?.openTemplates(),
    // Desktop: the Keychain Settings window. Browser: close Home and open the Settings panel, whose
    // API keys section has the write-only key fields.
    settings: () => setCustomiseOpen(true),
    openFile: async (read: () => Promise<OpenedFile | null>) => {
      if (!confirmDiscard()) return false
      const file = await read()
      if (!file) return false
      setFileReport(null)
      await openDecoded(file)
      rememberWebRecent(file)
      return true
    },
  }), [confirmDiscard, handleOpen, loadWorkbook, openDecoded])

  // Shell actions for the command palette, shortcuts, version history and files the OS opens with the installed app.
  useEffect(() => {
    setAppActions({
      newWorkbook: handleNew,
      open: () => void handleOpen(),
      save: () => void handleSave(),
      saveAs: () => void handleSaveAs(),
      exportAs: (format) => void handleExport(format),
      openBytes: async (name, bytes) => {
        if (!confirmDiscard()) return
        await openDecoded({ name, bytes, ref: null })
      },
      replaceContents: (data) => {
        if (docRef.current.shared) {
          setStatus({ kind: 'error', text: 'A shared workbook cannot be replaced by an old version: open the version as a copy instead.' })
          return false
        }
        const { name, ref } = docRef.current
        // An older version of the open document: it keeps the document's provenance.
        const current = engineRef.current?.univerAPI.getActiveWorkbook()?.getId()
        loadWorkbook(data, { name, ref }, provenanceOf(current) === 'new' ? 'new' : 'opened')
        setDoc((d) => ({ ...d, dirty: true }))
        return true
      },
      openShared: (data, { name, unitId }) => {
        setHome(null)
        loadWorkbook(data, { name, ref: null, shared: true }, 'collab', unitId)
      },
      confirmDiscard,
      info: () => ({ name: docRef.current.name, dirty: docRef.current.dirty, saved: docRef.current.ref !== null, shared: !!docRef.current.shared }),
    })
    return () => setAppActions(null)
  }, [confirmDiscard, handleExport, handleNew, handleOpen, handleSave, handleSaveAs, loadWorkbook, openDecoded])

  useEffect(() => {
    handleLaunchedFiles(async (name, bytes) => {
      if (!confirmDiscard()) return
      setHome(null)
      await openDecoded({ name, bytes, ref: null })
    })
    return onInstallAvailability(() => setInstallable(installAvailable()))
  }, [confirmDiscard, openDecoded])

  useEffect(() => {
    const stopConnectivity = onConnectivityChange(setOnline)
    const stopWorker = onServiceWorkerChange(() => setUpdateReady(updateAvailable()))
    return () => {
      stopConnectivity()
      stopWorker()
    }
  }, [])

  /** The update toast's Reload: asks first when there are unsaved changes, then lets the new version take over. */
  const reloadForUpdate = useCallback(() => {
    if (docRef.current.dirty && !window.confirm('You have unsaved changes. Reload now to start the new version? Changes since the last autosave could be lost; choose Cancel to save first.')) return
    reloadingForUpdateRef.current = true
    if (!applyUpdate()) reloadingForUpdateRef.current = false
  }, [])

  // Keyboard shortcuts on the web. The desktop app uses its native menu instead.
  useEffect(() => {
    if (desktop) return
    const onKeyDown = (event: KeyboardEvent) => {
      if (!(event.metaKey || event.ctrlKey) || event.altKey) return
      const key = event.key.toLowerCase()
      if (key === 's') {
        event.preventDefault()
        event.stopPropagation()
        void (event.shiftKey ? handleSaveAs() : handleSave())
      } else if (key === 'o' && !event.shiftKey) {
        event.preventDefault()
        event.stopPropagation()
        void handleOpen()
      }
    }
    window.addEventListener('keydown', onKeyDown, true)
    return () => window.removeEventListener('keydown', onKeyDown, true)
  }, [handleOpen, handleSave, handleSaveAs])

  // Native menu commands from the desktop shell.
  useEffect(() => {
    if (!desktop) return
    return desktop.onMenu((action) => {
      if (action === 'new') handleNew()
      else if (action === 'home') toggleHome()
      else if (action === 'open') void handleOpen()
      else if (action === 'save') void handleSave()
      else if (action === 'save-as') void handleSaveAs()
      else if (action === 'rename') openRename()
      else if (action === 'export-xlsx') void handleExport('xlsx')
      else if (action === 'export-csv') void handleExport('csv')
      else if (action === 'print') getPrintActions()?.open('print')
      else if (action === 'export-pdf') getPrintActions()?.open('pdf')
      else if (action === 'undo') void engineRef.current?.univerAPI.undo()
      else if (action === 'redo') void engineRef.current?.univerAPI.redo()
      else if (action === 'palette') getWorkbookActions()?.openPalette()
      else if (action === 'shortcuts') getWorkbookActions()?.openShortcuts()
      else if (action === 'revert') {
        // The shell has already asked; re-read the file this window saved or opened.
        const ref = docRef.current.ref
        if (ref?.kind !== 'desktop' || !desktop?.readFile) return
        void desktop.readFile({ path: ref.path }).then((file) => {
          if (file) return openDecoded({ name: file.name, bytes: new Uint8Array(file.data), ref: { kind: 'desktop', path: file.path } })
          report('error', 'The saved file could not be read.')
        }, (error: unknown) => report('error', `Could not revert: ${error instanceof Error ? error.message : String(error)}`))
      }
    })
  }, [handleExport, handleNew, handleOpen, handleSave, handleSaveAs, openDecoded, openRename, report, toggleHome])

  // Desktop shell: files it opens in this window, saves it asks for before closing, and the menu bar's commands.
  useEffect(() => {
    if (!desktop) return
    const stops: Array<(() => void) | undefined> = []
    stops.push(desktop.onSaveRequest?.(() => handleSave()))
    stops.push(desktop.onOpenFile?.((file) => {
      setFileReport(null)
      setHome(null)
      void openDecoded({ name: file.name, bytes: new Uint8Array(file.data), ref: { kind: 'desktop', path: file.path } })
    }))
    // The palette's commands, by id, as last sent to the shell.
    let byId = new Map<string, () => void>()
    const sendCommands = () => {
      const items = getWorkbookActions()?.paletteItems().filter((item) => item.kind === 'Command' || item.kind === 'App')
      if (!items?.length || !desktop?.setMenuCommands) return
      byId = new Map(items.map((item) => [item.id, item.run]))
      desktop.setMenuCommands(items.map(({ id, title, detail, shortcut }) => ({ id, title, detail, shortcut })))
    }
    stops.push(desktop.onMenuCommand?.((id) => byId.get(id)?.()))
    // Settings changed and the local server restarted: features re-check (src/app/offline.ts).
    stops.push(desktop.onServerRestarted?.(() => window.dispatchEvent(new Event(SERVER_RESTARTED_EVENT))))
    // Features add ribbon commands as they load, so the list is sent again a little later and on focus.
    const timers = [setTimeout(sendCommands, 500), setTimeout(sendCommands, 4000)]
    window.addEventListener('focus', sendCommands)
    return () => {
      timers.forEach(clearTimeout)
      window.removeEventListener('focus', sendCommands)
      stops.forEach((stop) => stop?.())
    }
  }, [handleSave, openDecoded])

  // Desktop app: Home at start, when the shell says this window shows it (asked once per window).
  useEffect(() => {
    if (!desktop?.welcome) return
    let live = true
    desktop.welcome.state().then((answer) => {
      // The shell answers this once per window: the Settings switch takes its value from the same answer.
      if (live && answer) setHomeAtStart(answer.showAtStart)
      if (live && answer?.show) setHome({ showAtStart: answer.showAtStart })
    }, () => undefined)
    return () => { live = false }
  }, [])

  // Window title and unsaved-changes warning.
  useEffect(() => {
    document.title = `${doc.dirty ? '• ' : ''}${doc.name} – Spreads`
    desktop?.setDocumentState({ title: doc.name, dirty: doc.dirty, path: doc.ref?.kind === 'desktop' ? doc.ref.path : null })
    if (!doc.dirty) return
    const warn = (event: BeforeUnloadEvent) => {
      // The user already agreed to reload for an update (reloadForUpdate asked about unsaved changes).
      if (!reloadingForUpdateRef.current) event.preventDefault()
    }
    window.addEventListener('beforeunload', warn)
    return () => window.removeEventListener('beforeunload', warn)
  }, [doc.name, doc.dirty, doc.ref])

  // Status messages fade after a few seconds; errors stay until the next action.
  useEffect(() => {
    if (status?.kind !== 'info') return
    const timer = setTimeout(() => setStatus(null), 4000)
    return () => clearTimeout(timer)
  }, [status])

  // The Customise panel opens from the file bar's gear, View → Appearance and the command palette.
  useEffect(() => onOpenCustomise(() => setCustomiseOpen(true)), [])
  // Report a Problem opens from the Help tab, the command palette and the problems hint.
  useEffect(() => onOpenReportDialog(setReportTab), [])
  // Backup opens from the Help tab, the command palette, Customise and the backup status.
  useEffect(() => onOpenBackupDialog(setBackupTab), [])
  // An error the shell shows the user is not news for the "problems logged" hint.
  useEffect(() => {
    if (status?.kind === 'error') noteHandledError()
  }, [status])

  // Coloured icons off (Customise → Features): app.css maps the --sa-ic-* colours to the text colour.
  useEffect(() => {
    if (settings.iconColors) delete document.documentElement.dataset.iconColors
    else document.documentElement.dataset.iconColors = 'off'
  }, [settings.iconColors])

  // Animations off (Customise → Features, or the system's "reduce motion"): one attribute on <html> that app.css keys on.
  useEffect(() => {
    const query = typeof matchMedia === 'function' ? matchMedia('(prefers-reduced-motion: reduce)') : null
    const apply = () => {
      if (settings.reduceMotion || query?.matches) document.documentElement.dataset.reduceMotion = ''
      else delete document.documentElement.dataset.reduceMotion
    }
    apply()
    query?.addEventListener('change', apply)
    return () => query?.removeEventListener('change', apply)
  }, [settings.reduceMotion])

  // Auto-hide file bar: pointer, keyboard focus and open menus decide when it shows (src/app/auto-hide.ts).
  useEffect(() => {
    const bar = autoHideRef.current!
    bar.setEnabled(settings.autoHideBar)
    if (!settings.autoHideBar) return
    const inBar = (target: EventTarget | null) => target instanceof Node && !!headerRef.current?.contains(target)
    const onMove = (event: PointerEvent) => bar.pointerAt(event.clientY, inBar(event.target))
    const onLeave = () => bar.pointerLeftWindow()
    const onDown = (event: PointerEvent) => {
      if (!inBar(event.target) && !(event.target instanceof Element && event.target.closest('.app-bar-handle'))) bar.pressOutside()
    }
    // Only keyboard focus keeps the bar: a mouse click leaves focus on the button it pressed.
    const onFocusIn = (event: FocusEvent) => {
      let keyboard = false
      try {
        keyboard = inBar(event.target) && (event.target as Element).matches(':focus-visible')
      } catch {
        keyboard = inBar(event.target)
      }
      bar.setFocusWithin(keyboard)
    }
    const onFocusOut = (event: FocusEvent) => {
      if (!inBar(event.relatedTarget)) bar.setFocusWithin(false)
    }
    window.addEventListener('pointermove', onMove, { passive: true })
    window.addEventListener('pointerdown', onDown, true)
    document.documentElement.addEventListener('mouseleave', onLeave)
    document.addEventListener('focusin', onFocusIn)
    document.addEventListener('focusout', onFocusOut)
    return () => {
      window.removeEventListener('pointermove', onMove)
      window.removeEventListener('pointerdown', onDown, true)
      document.documentElement.removeEventListener('mouseleave', onLeave)
      document.removeEventListener('focusin', onFocusIn)
      document.removeEventListener('focusout', onFocusOut)
    }
  }, [settings.autoHideBar])
  useEffect(() => autoHideRef.current!.setPopupOpen(exportOpen), [exportOpen])
  useEffect(() => () => autoHideRef.current?.dispose(), [])

  const phoneExport = useCallback((format: PhoneExport) => {
    if (format === 'pdf') getPrintActions()?.open('pdf')
    else void handleExport(format)
  }, [handleExport])
  const phoneNotify = useCallback((text: string, kind: 'info' | 'error' = 'info') => report(kind, text), [report])
  const phoneActions = useMemo(() => ({
    home: toggleHome,
    newWorkbook: handleNew,
    newFromTemplate: () => getWorkbookActions()?.openTemplates(),
    open: () => void handleOpen(),
    save: () => void handleSave(),
    saveAs: () => void handleSaveAs(),
    share: () => void getCollab()?.afterSignIn('share'),
    versions: () => getWorkbookActions()?.openVersions(),
    exportAs: phoneExport,
    customise: () => setCustomiseOpen(true),
    report: () => openReportDialog('report'),
    commands: () => getWorkbookActions()?.openPalette(),
  }), [handleNew, handleOpen, handleSave, handleSaveAs, phoneExport, toggleHome])

  const barHidden = settings.autoHideBar && !barVisible
  const activeSheet = () => engineRef.current?.univerAPI.getActiveWorkbook()?.getActiveSheet() as { hasHiddenGridLines?(): boolean; setHiddenGridlines?(hidden: boolean): unknown } | undefined


  const quickItems: Array<{ id: QuickAccessId; label: string; run: () => void }> = [
    { id: 'home', label: 'Home', run: toggleHome },
    { id: 'new', label: 'New', run: handleNew },
    { id: 'template', label: 'New from Template…', run: () => getWorkbookActions()?.openTemplates() },
    { id: 'open', label: 'Open', run: () => void handleOpen() },
    { id: 'save', label: 'Save', run: () => void handleSave() },
    { id: 'saveAs', label: 'Save As', run: () => void handleSaveAs() },
    { id: 'undo', label: 'Undo', run: () => void engineRef.current?.univerAPI.undo() },
    { id: 'redo', label: 'Redo', run: () => void engineRef.current?.univerAPI.redo() },
    { id: 'share', label: 'Share…', run: () => void getCollab()?.afterSignIn('share') },
    { id: 'openShared', label: 'Open Shared…', run: () => void getCollab()?.afterSignIn('open') },
    { id: 'history', label: 'Version History', run: () => getWorkbookActions()?.openVersions() },
    { id: 'print', label: 'Print', run: () => getPrintActions()?.open('print') },
    { id: 'export', label: 'Export', run: () => setExportOpen(true) },
  ]

  return (
    <div className={`app${settings.autoHideBar ? ' app--autohide' : ''}${phone ? ' app--phone' : ''}`}>
      {phone && (
        <Suspense fallback={null}>
          <PhoneShell engine={engine} grid={gridElement} bottom={phoneBottom} name={doc.name} dirty={doc.dirty} status={status} actions={phoneActions} notify={phoneNotify} />
        </Suspense>
      )}
      {settings.autoHideBar && barHidden && (
        <button type="button" className="app-bar-handle" aria-label="Show the file bar" title="Show the file bar" onClick={() => autoHideRef.current!.tap()}>▾</button>
      )}
      <header ref={headerRef} className={`app-bar app-bar--labels-${settings.barLabels}${barHidden ? ' app-bar--hidden' : ''}${home ? ' app-bar--home' : ''}`} data-hidden={barHidden ? 'true' : undefined}>
        <div className="app-bar__left">
          <AppLogo />
          <nav className="app-bar__actions">
            {on('home') && <button ref={homeButtonRef} type="button" title="Home: all your files" aria-pressed={!!home} onClick={toggleHome}><BarIcon.Home /><span className="app-bar__label">Home</span></button>}
            {on('new') && <button type="button" title="New" onClick={handleNew}><BarIcon.New /><span className="app-bar__label">New</span></button>}
            {on('template') && <button type="button" title="New from Template…" onClick={() => getWorkbookActions()?.openTemplates()}><BarIcon.Template /><span className="app-bar__label">New from Template…</span></button>}
            {on('open') && <button type="button" title="Open" onClick={() => void handleOpen()}><BarIcon.Open /><span className="app-bar__label">Open</span></button>}
            {on('save') && <button type="button" title="Save" onClick={() => void handleSave()}><BarIcon.Save /><span className="app-bar__label">Save</span></button>}
            {on('saveAs') && <button type="button" title="Save As" onClick={() => void handleSaveAs()}><BarIcon.SaveAs /><span className="app-bar__label">Save As</span></button>}
            {on('share') && <button type="button" title="Share this workbook for live editing, or manage its share links" onClick={() => void getCollab()?.afterSignIn('share')}><BarIcon.Share /><span className="app-bar__label">Share…</span></button>}
            {on('openShared') && <button type="button" title="Open a workbook shared on the collaboration server" onClick={() => void getCollab()?.afterSignIn('open')}><BarIcon.OpenShared /><span className="app-bar__label">Open Shared…</span></button>}
            {on('history') && <button type="button" title="Autosaved and saved versions of this document" onClick={() => getWorkbookActions()?.openVersions()}><BarIcon.History /><span className="app-bar__label">Version History</span></button>}
            {on('print') && <button type="button" title="Print Preview (Ctrl+P)" onClick={() => getPrintActions()?.open('print')}><BarIcon.Print /><span className="app-bar__label">Print</span></button>}
            {on('undo') && <button type="button" title="Undo (Ctrl+Z)" aria-label="Undo" onClick={() => void engineRef.current?.univerAPI.undo()}><QuickIcon.Undo /></button>}
            {on('redo') && <button type="button" title="Redo (Ctrl+Y)" aria-label="Redo" onClick={() => void engineRef.current?.univerAPI.redo()}><QuickIcon.Redo /></button>}
            {(on('export') || exportOpen) && <div className="app-bar__menu">
              <button type="button" title="Export to another format" aria-haspopup="menu" aria-expanded={exportOpen} onClick={() => setExportOpen((open) => !open)}>
                <BarIcon.Export /><span className="app-bar__label">Export</span> ▾
              </button>
              {exportOpen && (
                <div className="app-bar__popup" role="menu" onMouseLeave={() => setExportOpen(false)}>
                  <MenuItem label="Excel workbook (.xlsx)" onClick={() => void handleExport('xlsx')} />
                  <MenuItem label="Excel workbook with password (.xlsx)…" description="Encrypt with Password: Excel asks for the password to open the file" onClick={() => void handleExport('xlsx-password')} />
                  <MenuItem label="Excel macro-enabled workbook (.xlsm)" description="Keeps the VBA macros of an imported .xlsm (they never run in this app)" onClick={() => void handleExport('xlsm')} />
                  <MenuItem label="OpenDocument spreadsheet (.ods)" description="OpenDocument spreadsheet, for LibreOffice" onClick={() => void handleExport('ods')} />
                  <MenuItem label="Current sheet as CSV" onClick={() => void handleExport('csv')} />
                  <MenuItem label="Current sheet as Markdown (.md)" onClick={() => void handleExport('md')} />
                  <MenuItem label="All sheets as Markdown (.md)" onClick={() => void handleExport('md-all')} />
                  <MenuItem label="Web page (.html)" onClick={() => void handleExport('html')} />
                  <MenuItem label="Parquet (.parquet)…" description="A range or a data table as a Parquet file" onClick={() => void handleExport('parquet')} />
                  <MenuItem label="PDF…" onClick={() => { setExportOpen(false); getPrintActions()?.open('pdf') }} />
                  <MenuItem label="PowerPoint (.pptx)…" description="The selection as a native table, a chart or a notebook as 16:9 slides" onClick={() => { setExportOpen(false); getPresentActions()?.openExport('pptx') }} />
                  <MenuItem label="Word (.docx)…" description="The selection as a table, a chart or a notebook as a Word document" onClick={() => { setExportOpen(false); getPresentActions()?.openExport('docx') }} />
                </div>
              )}
            </div>}
            <div className="app-bar__menu">
              <button type="button" className="app-bar__more" title="More commands, and which ones stay on this bar" aria-label="Customize Quick Access Toolbar" aria-haspopup="menu" aria-expanded={quickOpen} onClick={() => setQuickOpen((open) => !open)}><QuickIcon.More /></button>
              {quickOpen && (
                <div className="app-bar__popup app-bar__quick" role="menu" aria-label="Quick access toolbar">
                  <p className="app-bar__quick-title">Tick a command to keep it on the bar</p>
                  {quickItems.map((item) => (
                    <div key={item.id} className="app-bar__quick-row">
                      <input type="checkbox" aria-label={`Keep ${item.label} on the bar`} checked={on(item.id)} onChange={() => toggleQuickAccess(item.id)} />
                      <button type="button" role="menuitem" onClick={() => { setQuickOpen(false); item.run() }}>{item.label}</button>
                    </div>
                  ))}
                </div>
              )}
            </div>
            {installable && <button type="button" title="Install this app on your computer" onClick={() => void promptInstall()}><BarIcon.Install /><span className="app-bar__label">Install app</span></button>}
          </nav>
        </div>
        <div className="app-bar__doc" title={doc.dirty ? 'Unsaved changes' : undefined}>
          <button type="button" className="app-bar__name" title="Rename…" aria-label={`${doc.name}: rename`} onClick={openRename}>{doc.name}</button>
          {doc.dirty && <span className="app-bar__dirty" role="img" aria-label="Unsaved changes" />}
        </div>
        <div className="app-bar__end">
          {branchChip.name && (
            <button type="button" className="app-bar__branch" title="This workbook is on a branch. Click to switch branches or merge (Review › Branches)." onClick={openBranchesFromChip}>
              Branch: {branchChip.name}
            </button>
          )}
          <CollabBar sheetNameOf={(sheetId) => engineRef.current?.univerAPI.getActiveWorkbook()?.getSheetBySheetId(sheetId)?.getSheetName() ?? null} />
          <div className={`app-bar__status${status?.kind === 'error' ? ' app-bar__status--error' : ''}`} role="status">
            {status?.text}
          </div>
          {problems > 0 && (
            <button type="button" className="app-bar__problems" title="Errors were logged on this computer. Open Report a Problem to look at them." onClick={() => openReportDialog('log')}>
              {problems === 1 ? '1 problem logged' : `${problems} problems logged`}
            </button>
          )}
          {alertsUnseen > 0 && (
            <button type="button" className="app-bar__alerts" title="Alerts fired since you last looked. Open the Alerts log." onClick={() => openAlertsDialog('log')}>
              {alertsUnseen === 1 ? '1 alert' : `${alertsUnseen} alerts`}
            </button>
          )}
          {circularity.text && (
            <button
              type="button"
              className={`app-bar__circ app-bar__circ--${circularity.tone}`}
              data-testid="circularity-chip"
              title={circularity.suggestBreak ? 'The model is diverging. Open Circularity to break the loop with the circuit breaker.' : 'Circular references and iterative calculation. Open Circularity.'}
              onClick={openCircularityFromChip}
            >
              {circularity.text}{circularity.suggestBreak ? ' — break?' : ''}
            </button>
          )}
          {!online && (
            <span className="app-bar__offline" role="status" title={OFFLINE_SUMMARY}>
              Offline
            </span>
          )}
          {backupStatus.state === 'paused' && (
            <button type="button" className="app-bar__backup" title="The browser needs your permission again to write to the backup folder" onClick={() => void reconnectBackup()}>
              Backup paused — click to reconnect
            </button>
          )}
          {backupStatus.state === 'error' && (
            <button type="button" className="app-bar__backup app-bar__backup--error" title={backupStatus.message ?? 'The last backup failed'} onClick={() => openBackupDialog('backup')}>
              Backup failed
            </button>
          )}
          <div className="app-bar__right">
            <div className="app-bar__menu">
              <button type="button" className="app-bar__share" title="Share: invite people, send a copy" aria-label="Sharing options" aria-haspopup="menu" aria-expanded={shareOpen} onClick={() => setShareOpen((open) => !open)}><QuickIcon.Share /></button>
              {shareOpen && (
                <div className="app-bar__popup app-bar__popup--right" role="menu" aria-label="Sharing options" onMouseLeave={() => setShareOpen(false)}>
                  <p className="app-bar__quick-title">Sharing options</p>
                  <MenuItem label="Invite people…" description="Share this workbook for live editing, and copy its links" onClick={() => { setShareOpen(false); void getCollab()?.afterSignIn('share') }} />
                  <MenuItem label="Open a shared workbook…" description="One that someone shared with you" onClick={() => { setShareOpen(false); void getCollab()?.afterSignIn('open') }} />
                  <MenuItem label="Send a copy: Excel workbook (.xlsx)" description="Saves a copy you can attach to a message" onClick={() => { setShareOpen(false); void handleExport('xlsx') }} />
                  <MenuItem label="Send a copy: PDF…" onClick={() => { setShareOpen(false); getPrintActions()?.open('pdf') }} />
                  {installable && <MenuItem label="Install the app…" description="On this computer, in its own window" onClick={() => { setShareOpen(false); void promptInstall() }} />}
                </div>
              )}
            </div>
            <BarSearch />
            <button type="button" className="app-bar__settings" title="Settings: API keys, theme, layout and features" aria-label="Settings" aria-haspopup="dialog" aria-expanded={customiseOpen} onClick={() => setCustomiseOpen((open) => !open)}>
              <BarIcon.Settings />
            </button>
          </div>
        </div>
      </header>
      {((updateReady && !updateDismissed) || !online) && (
        <div className="sa-sw-toasts">
          {updateReady && !updateDismissed && (
            <div className="sa-sw-toast" role="status" aria-label="Update available">
              <span>Update available</span>
              <button type="button" className="sa-sw-toast__primary" onClick={reloadForUpdate}>Reload</button>
              <button type="button" aria-label="Not now" title="Not now: the new version starts the next time the app opens" onClick={() => setUpdateDismissed(true)}>✕</button>
            </div>
          )}
          {!online && <div className="sa-sw-toast sa-sw-toast--phone-offline" role="status">Offline: {OFFLINE_SUMMARY}</div>}
        </div>
      )}
      {customiseOpen && (
        <Suspense fallback={null}>
          <CustomisePanel
            onClose={() => setCustomiseOpen(false)}
            homeAtStart={{ value: homeAtStart, set: changeHomeAtStart }}
            gridlines={{
              get: () => {
                try {
                  const sheet = activeSheet()
                  return sheet?.hasHiddenGridLines ? !sheet.hasHiddenGridLines() : null
                } catch {
                  return null
                }
              },
              set: (show) => void activeSheet()?.setHiddenGridlines?.(!show),
            }}
          />
        </Suspense>
      )}
      {reportTab && (
        <Suspense fallback={null}>
          <ReportDialog
            initialTab={reportTab}
            onClose={() => setReportTab(null)}
            workbookBytes={() => snapshot('sheet')}
            onSaved={(name) => report('info', `Saved ${name}`)}
          />
        </Suspense>
      )}
      {backupTab && (
        <Suspense fallback={null}>
          <BackupDialog initialTab={backupTab} onClose={() => setBackupTab(null)} onOpened={(name) => report('info', `Opened ${name}`)} />
        </Suspense>
      )}
      {home && (
        <Suspense fallback={null}>
          <HomePage
            actions={homeActions}
            desktopHome={desktop?.home}
            desktopWelcome={desktop?.welcome}
            showAtStart={home.showAtStart}
            onShowAtStartChange={changeHomeAtStart}
            onClose={closeHome}
            anchor={headerRef}
            engineReady={!!engine}
          />
        </Suspense>
      )}
      <main ref={gridRef} className="app-grid" />
      {phone && <div ref={setPhoneBottom} className="ph-bottom-slot" />}
      {fileReport && <ReportPanel report={fileReport} onClose={() => setFileReport(null)} />}
      {parquetRequest && (
        <ParquetDialog
          choices={parquetRequest.choices}
          tables={parquetRequest.tables}
          busy={parquetRequest.busy}
          error={parquetRequest.error}
          onCancel={() => setParquetRequest(null)}
          onSubmit={(source, name) => {
            setParquetRequest((current) => current && { ...current, busy: true, error: null })
            void (async () => {
              try {
                const { exportParquet } = await import('../io/parquet')
                const bytes = await exportParquet(source)
                setParquetRequest(null)
                const saved = await saveFileAs(name, bytes, 'parquet')
                if (saved) report('info', `Exported ${saved.name}`)
              } catch (error) {
                setParquetRequest((current) => current && { ...current, busy: false, error: error instanceof Error ? error.message : String(error) })
              }
            })()
          }}
        />
      )}
      {encryptRequest && (
        <EncryptDialog
          fileName={doc.name}
          busy={encryptRequest.busy}
          error={encryptRequest.error}
          onSubmit={(password) => void exportEncrypted(password)}
          onCancel={() => setEncryptRequest(null)}
        />
      )}
      {renameRequest && (
        <RenameDialog
          name={doc.name}
          hasFile={!!doc.ref}
          busy={renameRequest.busy}
          error={renameRequest.error}
          onSubmit={(fileName) => void handleRename(fileName)}
          onCancel={() => setRenameRequest(null)}
        />
      )}
      {passwordRequest && (
        <PasswordDialog
          fileName={passwordRequest.file.name}
          error={passwordRequest.error}
          busy={passwordRequest.busy ?? false}
          onSubmit={(password) => {
            setPasswordRequest({ file: passwordRequest.file, error: null, busy: true })
            void openDecoded(passwordRequest.file, password)
          }}
          onCancel={() => setPasswordRequest(null)}
        />
      )}
    </div>
  )
}
