/**
 * The bank dialogs (lazy chunk): Bank / Accounting File… (import), Learn Categories…,
 * Reconcile with Ledger… and Duplicate Transactions. Everything from a file or the workbook is
 * rendered as text (React escapes it); no HTML from data.
 */
import { type ReactNode, useEffect, useMemo, useRef, useState, useSyncExternalStore } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { useEscapeToClose } from '../../../app/use-escape'
import type { CellScalar } from '../../../data/model'
import { parseAmountText } from '../../../query/bank-steps'
import type { Query } from '../../../query/model'
import { DATE_ORDER_LABELS, type DateOrder, type DateOrderGuess } from '../dates'
import type { DuplicateGroup } from '../duplicates'
import { proposeRules, type RuleProposal, unlearnable } from '../learn'
import type { ReadFile } from '../parse'
import { choicesProblem, defaultChoices, type ImportChoices } from '../plan'
import { PRESETS, type PresetId, type Role, ROLE_LABELS } from '../presets'
import { DEFAULT_RECON_OPTIONS, guessColumns, type ReconResult } from '../reconcile'
import type { BankService, LoadedRows } from '../service'
import type { ReconRecord, ReconSide } from '../store'
import './bank.css'

export type BankDialogKind = 'import' | 'learn' | 'reconcile' | 'duplicates'

export class BankDialogHost {
  private root: Root | null = null
  private element: HTMLElement | null = null
  kind: BankDialogKind | null = null
  session = 0
  private version = 0
  private readonly listeners = new Set<() => void>()
  private returnFocus: HTMLElement | null = null

  constructor(readonly service: BankService) {}

  readonly subscribe = (listener: () => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  readonly getVersion = () => this.version

  private changed(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  show(kind: BankDialogKind): void {
    if (!this.root) {
      this.element = document.createElement('div')
      document.body.appendChild(this.element)
      this.root = createRoot(this.element)
      this.root.render(<Host host={this} />)
    }
    if (!this.kind) this.returnFocus = document.activeElement instanceof HTMLElement ? document.activeElement : null
    this.kind = kind
    this.session++
    this.changed()
  }

  close(): void {
    this.kind = null
    this.changed()
    this.returnFocus?.focus?.()
    this.returnFocus = null
  }

  notify(text: string, type: 'success' | 'info' | 'warning' | 'error' = 'success'): void {
    this.service.api.showMessage({ content: text, type: type as never, duration: type === 'error' ? 8000 : 5000 })
  }

  dispose(): void {
    const root = this.root
    this.root = null
    if (root) queueMicrotask(() => root.unmount())
    this.element?.remove()
  }
}

function Host({ host }: { host: BankDialogHost }) {
  useSyncExternalStore(host.subscribe, host.getVersion)
  switch (host.kind) {
    case 'import': return <ImportDialog key={host.session} host={host} />
    case 'learn': return <LearnDialog key={host.session} host={host} />
    case 'reconcile': return <ReconcileDialog key={host.session} host={host} />
    case 'duplicates': return <DuplicatesDialog key={host.session} host={host} />
    default: return null
  }
}

function Dialog({ host, id, title, children, foot, wide }: { host: BankDialogHost; id: string; title: string; children: ReactNode; foot: ReactNode; wide?: boolean }) {
  useEscapeToClose(() => host.close())
  return (
    <div className="bnk-overlay" role="presentation" onMouseDown={(event) => event.target === event.currentTarget && host.close()}>
      <div className="bnk-dialog" role="dialog" aria-modal="true" aria-labelledby={`${id}-title`} data-testid={id} style={wide ? { width: 'min(96vw, 1040px)' } : undefined}>
        <div className="bnk-head">
          <h2 id={`${id}-title`}>{title}</h2>
          <button type="button" className="bnk-close" aria-label="Close" onClick={() => host.close()}>×</button>
        </div>
        <div className="bnk-body">{children}</div>
        <div className="bnk-foot">{foot}</div>
      </div>
    </div>
  )
}

function Field({ label, children, wide }: { label: string; children: ReactNode; wide?: boolean }) {
  return (
    <label className={`bnk-field${wide ? ' bnk-wide' : ''}`}>
      <span>{label}</span>
      {children}
    </label>
  )
}

const shown = (v: CellScalar | undefined) => (v === null || v === undefined ? '' : typeof v === 'number' ? String(Math.round(v * 100) / 100) : String(v))

// ------------------------------------------------------------------ import

const MAPPED_ROLES: Role[] = ['date', 'description', 'amount', 'moneyIn', 'moneyOut', 'balance', 'reference', 'fitid', 'memo', 'account']

function ImportDialog({ host }: { host: BankDialogHost }) {
  const { service } = host
  const [file, setFile] = useState<{ name: string; text: string } | null>(null)
  const [read, setRead] = useState<ReadFile | null>(null)
  const [choices, setChoices] = useState<ImportChoices | null>(null)
  const [dates, setDates] = useState<DateOrderGuess | null>(null)
  const [dateChosen, setDateChosen] = useState(false)
  const [destination, setDestination] = useState<'sheet' | 'duckdb'>('sheet')
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const input = useRef<HTMLInputElement>(null)
  useEffect(() => input.current?.focus(), [])

  const apply = (next: ReadFile) => {
    const start = defaultChoices(next.detection)
    setRead(next)
    setChoices(start.choices)
    setDates(start.dates)
    setDateChosen(!start.dates.ambiguous)
    setDestination(service.bigFile(next) ? 'duckdb' : 'sheet')
    setError(null)
  }

  const pick = async (picked: File | undefined) => {
    if (!picked) return
    setError(null)
    setBusy(true)
    try {
      const result = await service.readFile(picked)
      if (typeof result === 'string') {
        setRead(null)
        setChoices(null)
        setError(result)
        return
      }
      setFile({ name: picked.name, text: result.text })
      apply(result.read)
    } finally {
      setBusy(false)
    }
  }

  const changePreset = async (preset: PresetId) => {
    if (!file) return
    const { readBankFile } = await import('../parse')
    const next = readBankFile(file.text, preset)
    if (typeof next === 'string') setError(next)
    else apply(next)
  }

  const set = (patch: Partial<ImportChoices>) => setChoices((c) => (c ? { ...c, ...patch } : c))
  const setColumn = (role: Role, value: string) => setChoices((c) => {
    if (!c) return c
    const columns = { ...c.columns }
    if (value === '') delete columns[role]
    else columns[role] = Number(value)
    return { ...c, columns }
  })

  const problem = choices ? choicesProblem(choices) ?? (!dateChosen ? 'Choose the date format: the dates could be read either way.' : null) : null
  const headers = read?.detection.headers ?? []
  const preview = useMemo(() => {
    if (!read || !choices) return []
    const c = choices.columns
    return read.detection.rows.slice(0, 6).map((r) => {
      const cell = (role: Role) => (c[role] === undefined ? '' : r[c[role]!] ?? '')
      const amount = c.amount !== undefined
        ? parseAmountText(cell('amount'), choices.decimal)
        : (c.moneyIn === undefined && c.moneyOut === undefined ? null : Math.abs(parseAmountText(cell('moneyIn'), choices.decimal) ?? 0) - Math.abs(parseAmountText(cell('moneyOut'), choices.decimal) ?? 0))
      return { date: cell('date'), description: cell('description'), amount: amount === null ? '' : String(((choices.flip ? -amount : amount) + 0).toFixed(2)) }
    })
  }, [read, choices])

  const submit = async () => {
    if (!read || !choices || !file || problem) return
    setBusy(true)
    setError(null)
    try {
      const summary = await service.importFile(file.name, read, choices, destination)
      if (summary.error) {
        setError(`The query was saved but could not load: ${summary.error}`)
        return
      }
      const tail = summary.uncategorised === null ? '' : ` ${summary.uncategorised} uncategorised.`
      host.notify(`Imported ${summary.rows} transaction${summary.rows === 1 ? '' : 's'} as query "${summary.query.name}" (${summary.query.steps.length} steps).${tail}`)
      host.close()
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e))
    } finally {
      setBusy(false)
    }
  }

  const preset = choices ? PRESETS.find((p) => p.id === choices.preset) : null
  return (
    <Dialog host={host} id="bank-import" title="Import Bank or Accounting File" foot={(
      <>
        <span className="bnk-muted bnk-left">The file is read on this computer and never uploaded.</span>
        <button type="button" onClick={() => host.close()}>Cancel</button>
        <button type="button" className="bnk-primary" disabled={busy || !read || !!problem} onClick={() => void submit()}>{busy && read ? 'Importing…' : 'Import'}</button>
      </>
    )}>
      <Field label="File (CSV, OFX or QFX)" wide>
        <input ref={input} type="file" accept=".csv,.txt,.tsv,.ofx,.qfx,text/csv" aria-label="Bank or accounting file" onChange={(e) => void pick(e.target.files?.[0])} />
      </Field>
      {read && choices && dates && (
        <>
          <Field label="Layout">
            <select aria-label="Layout" value={choices.preset} onChange={(e) => void changePreset(e.target.value as PresetId)}>
              {PRESETS.filter((p) => (read.kind === 'ofx') === (p.id === 'ofx')).map((p) => <option key={p.id} value={p.id}>{p.label}{p.verified ? '' : ' (layout not verified)'}</option>)}
            </select>
          </Field>
          <Field label="Date format">
            <select aria-label="Date format" value={dateChosen ? choices.dateOrder : ''} onChange={(e) => { set({ dateOrder: e.target.value as DateOrder }); setDateChosen(!!e.target.value) }}>
              {!dateChosen && <option value="">Choose…</option>}
              {(Object.keys(DATE_ORDER_LABELS) as DateOrder[]).map((o) => <option key={o} value={o}>{DATE_ORDER_LABELS[o]}</option>)}
            </select>
          </Field>
          <Field label="Decimal mark">
            <select aria-label="Decimal mark" value={choices.decimal} onChange={(e) => set({ decimal: e.target.value === ',' ? ',' : '.' })}>
              <option value=".">1,234.56</option>
              <option value=",">1.234,56</option>
            </select>
          </Field>
          <Field label="Account name (optional)">
            <input value={choices.account} onChange={(e) => set({ account: e.target.value })} placeholder="e.g. Current account" />
          </Field>
          <p className="bnk-muted bnk-wide" aria-live="polite">{dates.reason}{read.detection.skipped ? ` ${read.detection.skipped} line${read.detection.skipped === 1 ? '' : 's'} above the headings skipped.` : ''}{preset?.note ? ` ${preset.note}` : ''}</p>
          <fieldset className="bnk-group">
            <legend>Columns</legend>
            {MAPPED_ROLES.map((role) => (
              <Field key={role} label={ROLE_LABELS[role]}>
                <select aria-label={ROLE_LABELS[role]} value={choices.columns[role] === undefined ? '' : String(choices.columns[role])} onChange={(e) => setColumn(role, e.target.value)}>
                  <option value="">(none)</option>
                  {headers.map((h, i) => <option key={i} value={i}>{h}</option>)}
                </select>
              </Field>
            ))}
          </fieldset>
          <fieldset className="bnk-group">
            <legend>Options</legend>
            <label className="bnk-check"><input type="checkbox" checked={choices.flip} onChange={(e) => set({ flip: e.target.checked })} />Flip signs (money out is positive in the file)</label>
            <label className="bnk-check"><input type="checkbox" checked={choices.dedupe} onChange={(e) => set({ dedupe: e.target.checked })} />Remove exact duplicate rows</label>
            <label className="bnk-check"><input type="checkbox" checked={choices.categorise} onChange={(e) => set({ categorise: e.target.checked })} />Add a Category column from the Category Rules table</label>
            <Field label="Load into">
              <select aria-label="Load into" value={destination} onChange={(e) => setDestination(e.target.value === 'duckdb' ? 'duckdb' : 'sheet')}>
                <option value="sheet">A table on a new sheet</option>
                <option value="duckdb">A data table (big files)</option>
              </select>
            </Field>
          </fieldset>
          <div className="bnk-table-wrap" role="region" aria-label="Preview of the first rows" tabIndex={0}>
            <table className="bnk-table">
              <thead><tr><th scope="col">Date (as in the file)</th><th scope="col">Description</th><th scope="col">Amount (signed)</th></tr></thead>
              <tbody>{preview.map((r, i) => <tr key={i}><td>{r.date}</td><td>{r.description}</td><td className="bnk-num">{r.amount}</td></tr>)}</tbody>
            </table>
          </div>
          <p className="bnk-muted bnk-wide">{read.detection.rows.length.toLocaleString()} rows. A query with visible clean-up steps reads them; edit it any time in the Query Editor.</p>
          {[...read.warnings, ...read.detection.problems].map((w, i) => <p key={i} className="bnk-note bnk-wide">{w}</p>)}
        </>
      )}
      {problem && read && <p className="bnk-error bnk-wide" role="status">{problem}</p>}
      {error && <p className="bnk-error bnk-wide" role="alert">{error}</p>}
    </Dialog>
  )
}

// ------------------------------------------------------------------ learn categories

function ImportPicker({ host, value, onChange }: { host: BankDialogHost; value: string; onChange(id: string): void }) {
  const imports = host.service.imports()
  return (
    <Field label="Import">
      <select aria-label="Import" value={value} onChange={(e) => onChange(e.target.value)}>
        {!imports.length && <option value="">(no bank imports yet)</option>}
        {imports.map(({ query }) => <option key={query.id} value={query.id}>{query.name}</option>)}
      </select>
    </Field>
  )
}

function LearnDialog({ host }: { host: BankDialogHost }) {
  const { service } = host
  const [queryId, setQueryId] = useState(() => service.imports()[0]?.query.id ?? '')
  const [rows, setRows] = useState<LoadedRows | null>(null)
  const [typed, setTyped] = useState<Record<number, string>>({})
  const [proposals, setProposals] = useState<RuleProposal[] | null>(null)
  const [chosen, setChosen] = useState<Set<number>>(new Set())
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)
  const [reload, setReload] = useState(0)
  const query: Query | null = service.queries().get(queryId)

  useEffect(() => {
    if (!query) return
    let live = true
    setRows(null)
    service.loadedRows(query, 20_000).then((r) => live && setRows(r), (e: unknown) => live && setError(e instanceof Error ? e.message : String(e)))
    return () => {
      live = false
    }
  }, [queryId, reload])

  const col = (name: string) => rows?.columns.indexOf(name) ?? -1
  const [d, a, c] = [col('Description'), col('Amount'), col('Category')]
  const shownRows = useMemo(() => {
    if (!rows) return []
    const indexed = rows.rows.map((r, i) => ({ r, i }))
    // Uncategorised rows first, so examples go where rules are missing.
    return [...indexed.filter(({ r }) => c < 0 || !r[c]), ...indexed.filter(({ r }) => c >= 0 && r[c])].slice(0, 200)
  }, [rows])
  const uncategorised = rows && c >= 0 ? rows.rows.filter((r) => !r[c]).length : null
  const categories = useMemo(() => [...new Set([...(rows && c >= 0 ? rows.rows.map((r) => r[c]).filter(Boolean).map(String) : []), ...Object.values(typed).filter(Boolean)])].sort(), [rows, typed])

  const propose = () => {
    if (!rows || d < 0) return
    const examples = Object.entries(typed).filter(([, v]) => v.trim()).map(([i, category]) => {
      const r = rows.rows[Number(i)]
      return { description: String(r[d] ?? ''), amount: a >= 0 && typeof r[a] === 'number' ? r[a] as number : null, category }
    })
    const sample = rows.rows.slice(0, 5000).map((r) => ({ description: String(r[d] ?? ''), amount: a >= 0 && typeof r[a] === 'number' ? r[a] as number : null }))
    const existing = service.rules().rules
    const found = proposeRules(examples, sample, existing)
    setProposals(found)
    setChosen(new Set(found.map((_, i) => i)))
    const missed = unlearnable(examples, found, existing)
    setError(missed.length ? `${missed.length} example${missed.length === 1 ? '' : 's'} had no merchant words of their own (another category shares them): add a rule by hand in the Category Rules table.` : null)
  }

  const add = async () => {
    if (!proposals) return
    setBusy(true)
    try {
      const rules = proposals.filter((_, i) => chosen.has(i)).map((p) => p.rule)
      await service.addRules(rules)
      host.notify(`Added ${rules.length} rule${rules.length === 1 ? '' : 's'} to the Category Rules table and refreshed the imports.`)
      setProposals(null)
      setTyped({})
      setReload((n) => n + 1)
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e))
    } finally {
      setBusy(false)
    }
  }

  const exampleCount = Object.values(typed).filter((v) => v.trim()).length
  return (
    <Dialog host={host} id="bank-learn" title="Learn Categories from Examples" wide foot={(
      <>
        <span className="bnk-muted bnk-left" aria-live="polite">{uncategorised === null ? '' : `Uncategorised: ${uncategorised} of ${rows?.rows.length ?? 0}`}</span>
        <button type="button" onClick={() => host.close()}>Close</button>
        {proposals
          ? <button type="button" className="bnk-primary" disabled={busy || !chosen.size} onClick={() => void add()}>{busy ? 'Adding…' : `Add ${chosen.size} rule${chosen.size === 1 ? '' : 's'}`}</button>
          : <button type="button" className="bnk-primary" disabled={!exampleCount} onClick={propose}>Propose rules</button>}
      </>
    )}>
      <ImportPicker host={host} value={queryId} onChange={(id) => { setQueryId(id); setTyped({}); setProposals(null) }} />
      <p className="bnk-muted bnk-wide">Type a category for a few rows. Rules are proposed from the merchant words; nothing is added until you review them.</p>
      {!query && <p className="bnk-note bnk-wide">Import a bank file first (Data › Get Data › Bank / Accounting File…).</p>}
      {query && !rows && !error && <p className="bnk-muted bnk-wide">Loading…</p>}
      {rows && d < 0 && <p className="bnk-error bnk-wide">This import has no Description column.</p>}
      {rows && d >= 0 && !proposals && (
        <div className="bnk-table-wrap" role="region" aria-label="Transactions" tabIndex={0} style={{ maxHeight: 360 }}>
          <datalist id="bnk-categories">{categories.map((x) => <option key={x} value={x} />)}</datalist>
          <table className="bnk-table">
            <thead><tr><th scope="col">Description</th><th scope="col">Amount</th><th scope="col">Category now</th><th scope="col">Example category</th></tr></thead>
            <tbody>
              {shownRows.map(({ r, i }) => (
                <tr key={i}>
                  <td title={String(r[d] ?? '')}>{shown(r[d])}</td>
                  <td className="bnk-num">{a >= 0 ? shown(r[a]) : ''}</td>
                  <td>{c >= 0 ? shown(r[c]) : ''}</td>
                  <td><input list="bnk-categories" aria-label={`Category for ${shown(r[d])}`} value={typed[i] ?? ''} onChange={(e) => setTyped((t) => ({ ...t, [i]: e.target.value }))} /></td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
      {proposals && (
        <div className="bnk-table-wrap" role="region" aria-label="Proposed rules" tabIndex={0}>
          <table className="bnk-table">
            <thead><tr><th scope="col">Add</th><th scope="col">Rule</th><th scope="col">Category</th><th scope="col">Examples</th><th scope="col">Rows matched</th><th scope="col">Changes other categories</th></tr></thead>
            <tbody>
              {proposals.map((p, i) => (
                <tr key={i}>
                  <td><input type="checkbox" aria-label={`Add rule ${p.rule.pattern}`} checked={chosen.has(i)} onChange={(e) => setChosen((s) => { const n = new Set(s); if (e.target.checked) n.add(i); else n.delete(i); return n })} /></td>
                  <td>Description contains "{p.rule.pattern}"</td>
                  <td>{p.rule.category}</td>
                  <td className="bnk-num">{p.covers.length}</td>
                  <td className="bnk-num">{p.matches}</td>
                  <td className="bnk-num">{p.changes}</td>
                </tr>
              ))}
              {!proposals.length && <tr><td colSpan={6}>No new rules: the current rules already give these categories, or the examples share all their words.</td></tr>}
            </tbody>
          </table>
        </div>
      )}
      {error && <p className="bnk-error bnk-wide" role="alert">{error}</p>}
    </Dialog>
  )
}

// ------------------------------------------------------------------ reconcile

type SideChoice = { kind: 'query' | 'table'; id: string } | { kind: 'range'; text: string }

function sideKey(side: SideChoice): string {
  return side.kind === 'range' ? 'range' : `${side.kind}:${side.id}`
}

function ReconcileDialog({ host }: { host: BankDialogHost }) {
  const { service } = host
  const imports = service.imports()
  const tables = service.sheetTables()
  const importTables = new Set(imports.map(({ query }) => query.tableId))
  const ledgerTables = tables.filter((t) => !importTables.has(t.id) && t.name !== 'Category_Rules')
  const previous = service.reconRecords()[0] ?? null
  const [bank, setBank] = useState<SideChoice>(() => (previous?.record.bank.kind === 'query' ? { kind: 'query', id: previous.record.bank.queryId } : imports[0] ? { kind: 'query', id: imports[0].query.id } : tables[0] ? { kind: 'table', id: tables[0].id } : { kind: 'range', text: '' }))
  const [ledger, setLedger] = useState<SideChoice>(() => (previous?.record.ledger.kind === 'table' ? { kind: 'table', id: previous.record.ledger.tableId } : ledgerTables[0] ? { kind: 'table', id: ledgerTables[0].id } : { kind: 'range', text: '' }))
  const [ledgerRows, setLedgerRows] = useState<LoadedRows | null>(null)
  const [cols, setCols] = useState<ReconRecord['ledgerColumns'] | null>(previous?.record.ledgerColumns ?? null)
  const [options, setOptions] = useState(previous?.record.options ?? DEFAULT_RECON_OPTIONS)
  const [result, setResult] = useState<ReconResult | null>(null)
  const [recordId, setRecordId] = useState<string>(previous?.id ?? service.newReconId())
  const [decisions, setDecisions] = useState<{ matched: Array<[string, string]>; separated: Array<[string, string]> }>({ matched: previous?.record.matched ?? [], separated: previous?.record.separated ?? [] })
  const [pickBank, setPickBank] = useState<string>('')
  const [pickLedger, setPickLedger] = useState<string>('')
  const [error, setError] = useState<string | null>(null)
  const [busy, setBusy] = useState(false)

  const toSide = (choice: SideChoice): ReconSide | string => (choice.kind === 'range' ? service.parseRange(choice.text) : choice.kind === 'query' ? { kind: 'query', queryId: choice.id } : { kind: 'table', tableId: choice.id })

  useEffect(() => {
    const side = toSide(ledger)
    if (typeof side === 'string') {
      setLedgerRows(null)
      return
    }
    let live = true
    service.sideRows(side).then((rows) => {
      if (!live) return
      setLedgerRows(rows)
      setCols((current) => {
        if (current && current.date < rows.columns.length && current.amount < rows.columns.length) return current
        const g = guessColumns(rows.columns)
        return { date: g.date ?? 0, amount: g.amount ?? Math.min(1, rows.columns.length - 1), text: g.text ?? null, reference: g.reference ?? null }
      })
    }, (e: unknown) => live && setError(e instanceof Error ? e.message : String(e)))
    return () => {
      live = false
    }
  }, [sideKey(ledger), ledger.kind === 'range' ? ledger.text : ''])

  const run = async (next = decisions, label?: string) => {
    const bankSide = toSide(bank)
    const ledgerSide = toSide(ledger)
    if (typeof bankSide === 'string') return setError(`Bank: ${bankSide}`)
    if (typeof ledgerSide === 'string') return setError(`Ledger: ${ledgerSide}`)
    if (!cols) return setError('Choose the ledger columns.')
    setBusy(true)
    setError(null)
    try {
      const record: ReconRecord = { kind: 'recon', name: 'Reconciliation', bank: bankSide, ledger: ledgerSide, ledgerColumns: cols, options, matched: next.matched, separated: next.separated, ...(service.reconRecords().find((r) => r.id === recordId)?.record.output ? { output: service.reconRecords().find((r) => r.id === recordId)!.record.output } : {}) }
      const out = await service.reconcile(recordId, record, label)
      setResult(out.result)
      setDecisions(next)
      setPickBank('')
      setPickLedger('')
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e))
    } finally {
      setBusy(false)
    }
  }

  const unmatch = (bankKey: string, ledgerKey: string) => void run({
    matched: decisions.matched.filter(([b, l]) => b !== bankKey || l !== ledgerKey),
    separated: [...decisions.separated, [bankKey, ledgerKey]],
  }, 'Reconciliation: unmatch')
  const matchPicked = () => {
    if (!pickBank || !pickLedger) return
    void run({ matched: [...decisions.matched, [pickBank, pickLedger]], separated: decisions.separated.filter(([b, l]) => b !== pickBank || l !== pickLedger) }, 'Reconciliation: match by hand')
  }

  const choiceSelect = (label: string, value: SideChoice, onChange: (c: SideChoice) => void, withImports: boolean, list: typeof tables) => (
    <Field label={label}>
      <select aria-label={label} value={sideKey(value)} onChange={(e) => {
        const v = e.target.value
        setRecordId(service.newReconId())
        setDecisions({ matched: [], separated: [] })
        setResult(null)
        if (v === 'range') onChange({ kind: 'range', text: '' })
        else {
          const [kind, ...rest] = v.split(':')
          onChange({ kind: kind as 'query' | 'table', id: rest.join(':') })
        }
      }}>
        {withImports && imports.map(({ query }) => <option key={query.id} value={`query:${query.id}`}>Import: {query.name}</option>)}
        {list.map((t) => <option key={t.id} value={`table:${t.id}`}>Table: {t.name}</option>)}
        <option value="range">A range…</option>
      </select>
    </Field>
  )

  const money = (n: number) => n.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })
  const day = (n: number) => new Date(n * 86_400_000).toISOString().slice(0, 10)
  const colSelect = (label: string, key: keyof ReconRecord['ledgerColumns'], optional: boolean) => (
    <Field label={label}>
      <select aria-label={`Ledger ${label.toLowerCase()} column`} value={cols?.[key] === null || cols?.[key] === undefined ? '' : String(cols[key])} onChange={(e) => setCols((c) => (c ? { ...c, [key]: e.target.value === '' ? (optional ? null : 0) : Number(e.target.value) } : c))}>
        {optional && <option value="">(none)</option>}
        {(ledgerRows?.columns ?? []).map((h, i) => <option key={i} value={i}>{h}</option>)}
      </select>
    </Field>
  )

  return (
    <Dialog host={host} id="bank-reconcile" title="Reconcile with Ledger" wide foot={(
      <>
        <span className="bnk-muted bnk-left">Writes a Reconciliation sheet (one undo step per run).</span>
        <button type="button" onClick={() => host.close()}>Close</button>
        <button type="button" className="bnk-primary" disabled={busy || !cols} onClick={() => void run()}>{busy ? 'Reconciling…' : result ? 'Run again' : 'Reconcile'}</button>
      </>
    )}>
      {choiceSelect('Bank transactions', bank, setBank, true, tables)}
      {bank.kind === 'range' && <Field label="Bank range"><input aria-label="Bank range" value={bank.text} placeholder="Sheet1!A1:D50" onChange={(e) => setBank({ kind: 'range', text: e.target.value })} /></Field>}
      {choiceSelect('Ledger', ledger, setLedger, false, ledgerTables)}
      {ledger.kind === 'range' && <Field label="Ledger range"><input aria-label="Ledger range" value={ledger.text} placeholder="Ledger!A1:D50" onChange={(e) => setLedger({ kind: 'range', text: e.target.value })} /></Field>}
      <fieldset className="bnk-group">
        <legend>Ledger columns</legend>
        {colSelect('Date', 'date', false)}
        {colSelect('Amount', 'amount', false)}
        {colSelect('Description', 'text', true)}
        {colSelect('Reference', 'reference', true)}
      </fieldset>
      <fieldset className="bnk-group">
        <legend>Matching</legend>
        <Field label="Dates within ± days"><input type="number" min={0} max={60} value={options.windowDays} onChange={(e) => setOptions((o) => ({ ...o, windowDays: Math.max(0, Math.min(60, Math.floor(Number(e.target.value) || 0))) }))} /></Field>
        <label className="bnk-check"><input type="checkbox" checked={options.useText} onChange={(e) => setOptions((o) => ({ ...o, useText: e.target.checked }))} />Prefer similar descriptions</label>
        <Field label="Ledger amounts">
          <select aria-label="Ledger amounts" value={options.ledgerSign} onChange={(e) => setOptions((o) => ({ ...o, ledgerSign: e.target.value === '-1' ? -1 : 1 }))}>
            <option value="1">Same sign as the bank (money in positive)</option>
            <option value="-1">Opposite sign</option>
          </select>
        </Field>
      </fieldset>
      {result && (
        <>
          <p className="bnk-note bnk-wide" aria-live="polite" data-testid="bank-recon-summary">
            {result.matches.length} matched · {result.unmatchedBank.length} unmatched bank item{result.unmatchedBank.length === 1 ? '' : 's'} · {result.unmatchedLedger.length} unmatched ledger item{result.unmatchedLedger.length === 1 ? '' : 's'} · difference {money(result.summary.difference)} (unexplained {money(result.summary.unexplained)})
          </p>
          <fieldset className="bnk-group">
            <legend>Unmatched bank items</legend>
            <div className="bnk-table-wrap" role="region" aria-label="Unmatched bank items" tabIndex={0}>
              <table className="bnk-table">
                <thead><tr><th scope="col">Pick</th><th scope="col">Date</th><th scope="col">Description</th><th scope="col">Amount</th></tr></thead>
                <tbody>{result.unmatchedBank.map((b) => <tr key={b.key}><td><input type="radio" name="bnk-pick-bank" aria-label={`Pick bank item ${b.text}`} checked={pickBank === b.key} onChange={() => setPickBank(b.key)} /></td><td>{day(b.day)}</td><td>{b.text}</td><td className="bnk-num">{money(b.amount)}</td></tr>)}</tbody>
              </table>
            </div>
          </fieldset>
          <fieldset className="bnk-group">
            <legend>Unmatched ledger items</legend>
            <div className="bnk-table-wrap" role="region" aria-label="Unmatched ledger items" tabIndex={0}>
              <table className="bnk-table">
                <thead><tr><th scope="col">Pick</th><th scope="col">Date</th><th scope="col">Description</th><th scope="col">Amount</th></tr></thead>
                <tbody>{result.unmatchedLedger.map((l) => <tr key={l.key}><td><input type="radio" name="bnk-pick-ledger" aria-label={`Pick ledger item ${l.text || l.reference || ''}`} checked={pickLedger === l.key} onChange={() => setPickLedger(l.key)} /></td><td>{day(l.day)}</td><td>{l.text || l.reference}</td><td className="bnk-num">{money(l.amount)}</td></tr>)}</tbody>
              </table>
            </div>
          </fieldset>
          <div className="bnk-wide"><button type="button" disabled={busy || !pickBank || !pickLedger} onClick={matchPicked}>Match the picked items</button></div>
          <fieldset className="bnk-group">
            <legend>Matched ({result.matches.length})</legend>
            <div className="bnk-table-wrap" role="region" aria-label="Matched pairs" tabIndex={0}>
              <table className="bnk-table">
                <thead><tr><th scope="col">Bank</th><th scope="col">Ledger</th><th scope="col">Amount</th><th scope="col">Days</th><th scope="col">How</th><th scope="col"><span className="bnk-muted">Action</span></th></tr></thead>
                <tbody>{result.matches.map((m) => (
                  <tr key={`${m.bank.key}|${m.ledger.key}`}>
                    <td>{day(m.bank.day)} {m.bank.text}</td><td>{day(m.ledger.day)} {m.ledger.text || m.ledger.reference}</td><td className="bnk-num">{money(m.bank.amount)}</td><td className="bnk-num">{m.days}</td>
                    <td>{m.manual ? 'Manual' : m.ambiguous ? 'Review' : 'Automatic'}</td>
                    <td><button type="button" disabled={busy} onClick={() => unmatch(m.bank.key, m.ledger.key)} aria-label={`Unmatch ${m.bank.text}`}>Unmatch</button></td>
                  </tr>
                ))}</tbody>
              </table>
            </div>
          </fieldset>
        </>
      )}
      {error && <p className="bnk-error bnk-wide" role="alert">{error}</p>}
    </Dialog>
  )
}

// ------------------------------------------------------------------ duplicates

function DuplicatesDialog({ host }: { host: BankDialogHost }) {
  const { service } = host
  const [data, setData] = useState<{ groups: DuplicateGroup[]; where: Map<string, { sheetId: string; row: number; column: number } | null> } | null>(null)
  const [error, setError] = useState<string | null>(null)
  useEffect(() => {
    let live = true
    service.duplicates().then((d) => live && setData(d), (e: unknown) => live && setError(e instanceof Error ? e.message : String(e)))
    return () => {
      live = false
    }
  }, [])
  const day = (n: number) => new Date(n * 86_400_000).toISOString().slice(0, 10)
  const total = data?.groups.reduce((s, g) => s + g.extra, 0) ?? 0
  return (
    <Dialog host={host} id="bank-duplicates" title="Duplicate Transactions" wide foot={<button type="button" onClick={() => host.close()}>Close</button>}>
      <p className="bnk-muted bnk-wide">Same account, date, amount and description across your imports. Nothing is deleted here: review each group, then remove rows in the query (or keep them if they are real).</p>
      {!data && !error && <p className="bnk-muted bnk-wide">Looking for duplicates…</p>}
      {data && (
        <>
          <p className="bnk-note bnk-wide" aria-live="polite">{data.groups.length ? `${data.groups.length} group${data.groups.length === 1 ? '' : 's'}, ${total} extra row${total === 1 ? '' : 's'}.` : 'No likely duplicates found.'}</p>
          {!!data.groups.length && (
            <div className="bnk-table-wrap" role="region" aria-label="Duplicate groups" tabIndex={0} style={{ maxHeight: 420 }}>
              <table className="bnk-table">
                <thead><tr><th scope="col">Confidence</th><th scope="col">Date</th><th scope="col">Amount</th><th scope="col">Description</th><th scope="col">Where</th><th scope="col"><span className="bnk-muted">Action</span></th></tr></thead>
                <tbody>{data.groups.flatMap((g, gi) => g.rows.map((r, ri) => {
                  const place = data.where.get(r.source)
                  return (
                    <tr key={`${gi}-${ri}`}>
                      <td>{ri === 0 ? <span className="bnk-badge">{g.confidence}</span> : ''}</td>
                      <td>{day(r.day)}</td>
                      <td className="bnk-num">{r.amount.toFixed(2)}</td>
                      <td>{r.description}</td>
                      <td>{r.source}, row {r.row + 1}</td>
                      <td>{place ? <button type="button" onClick={() => service.goTo(place.sheetId, place.row + r.row, place.column)} aria-label={`Go to ${r.source} row ${r.row + 1}`}>Go to</button> : <span className="bnk-muted">data table</span>}</td>
                    </tr>
                  )
                }))}</tbody>
              </table>
            </div>
          )}
        </>
      )}
      {error && <p className="bnk-error bnk-wide" role="alert">{error}</p>}
    </Dialog>
  )
}
