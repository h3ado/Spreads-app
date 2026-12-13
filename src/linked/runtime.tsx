/**
 * Linked data types, the lazy part: converting text cells, refreshing Stocks,
 * the card, Insert Data and the Data Selector.
 *
 * Converting a selection is one undo step: cells whose text changes to the
 * entity's name ("USA" -> "United States") and the entities themselves. Text
 * that matches nothing clearly is left as it is, marked "?" (for this session)
 * and queued in the Data Selector, where a person picks what it means.
 */
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { useEffect, useRef, useState, useSyncExternalStore } from 'react'
import { activeTarget, formulaCell, selectionOf, setCells, transaction, type Target, usedBounds } from '../tools/shared/sheet'
import { columnName } from '../tools/shared/cells'
import type { UnknownMark } from './index'
import {
  cellKey, entityFields, type FieldDef, fieldReference, type FieldValue, findField, isLinkedValue, type LinkedEntity, type LinkedType, TYPE_LABELS,
} from './model'
import type { LinkedStore } from './store'
import { clearHit, fetchProfiles, type Fetcher, searchStocks, type StockHit, stockEntity } from './stocks'
import './ui/linked.css'

type Engine = { univer: Univer; univerAPI: FUniver }

export interface CellAt {
  unitId: string
  sheetId: string
  row: number
  column: number
}

export type Candidate =
  | { kind: 'geography'; id: string; name: string; detail: string }
  | { kind: 'stock'; id: string; name: string; detail: string }

export interface SelectorItem extends CellAt {
  type: LinkedType
  text: string
  candidates: Candidate[]
  /** Why nothing was found, when the lookup itself failed. */
  problem?: string
}

export interface RuntimeOptions {
  unknown: Map<string, Map<string, UnknownMark>>
  refreshView: (unitId: string, sheetId: string) => void
  components: { card: string; button: string; selector: string }
  fetch?: Fetcher
}

/** A stock written as the cell shows it: "Microsoft Corp (XNAS:MSFT)". */
const DISPLAY_TICKER = /\(\s*((?:[A-Z]{4}:)?[A-Z0-9^][A-Z0-9.\-=^]{0,19})\s*\)\s*$/

const sameCell = (a: CellAt | null, b: CellAt | null) => !!a && !!b && a.unitId === b.unitId && a.sheetId === b.sheetId && a.row === b.row && a.column === b.column

let current: LinkedController | null = null

export function startLinkedData(engine: Engine, store: LinkedStore, options: RuntimeOptions): LinkedController {
  current?.dispose()
  current = new LinkedController(engine, store, options)
  return current
}

export class LinkedController {
  private readonly listeners = new Set<() => void>()
  private version = 0
  card: CellAt | null = null
  button: CellAt | null = null
  insertMenuOpen = false
  queue: SelectorItem[] = []
  busy = false
  private cardPopup: IDisposable | null = null
  private buttonPopup: IDisposable | null = null
  private sidebar: IDisposable | null = null
  private readonly offStore: () => void

  constructor(readonly engine: Engine, readonly store: LinkedStore, private readonly options: RuntimeOptions) {
    this.offStore = store.subscribe(() => this.changed())
  }

  // ------------------------------------------------------------------ state for the React parts

  subscribe = (listener: () => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getVersion = () => this.version

  private changed(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  private get api(): FUniver {
    return this.engine.univerAPI
  }

  private notify(text: string, kind: 'success' | 'info' | 'warning' | 'error' = 'info'): void {
    this.api.showMessage({ content: text, type: kind as never, duration: kind === 'error' || kind === 'warning' ? 6000 : 3500 })
  }

  private get fetcher(): Fetcher {
    return this.options.fetch ?? ((url, init) => fetch(url, init))
  }

  // ------------------------------------------------------------------ cells

  private targetFor(at: CellAt): Target | null {
    const workbook = this.api.getWorkbook(at.unitId)?.getWorkbook()
    const sheet = workbook?.getSheetBySheetId(at.sheetId)
    return workbook && sheet ? { workbook, sheet, unitId: at.unitId, subUnitId: at.sheetId } : null
  }

  private valueAt(at: CellAt): unknown {
    return this.targetFor(at)?.sheet.getCellRaw(at.row, at.column)?.v
  }

  /** The entity of a cell, if the cell is linked (its text still the entity's name). */
  entityAt(at: CellAt): LinkedEntity | null {
    const entity = this.store.entity(at.unitId, at.sheetId, cellKey(at.row, at.column))
    return isLinkedValue(entity, this.valueAt(at)) ? entity : null
  }

  private activeCell(): CellAt | null {
    const target = activeTarget(this.engine)
    const selection = selectionOf(this.engine)
    if (!target || !selection) return null
    const primary = this.api.getActiveWorkbook()?.getActiveSheet()?.getSelection()?.getCurrentCell()
    return { unitId: target.unitId, sheetId: target.subUnitId, row: primary?.actualRow ?? selection.startRow, column: primary?.actualColumn ?? selection.startColumn }
  }

  private cellByRef(ref?: string): CellAt | null {
    if (!ref) return this.activeCell()
    const fSheet = this.api.getActiveWorkbook()?.getActiveSheet()
    const workbook = this.api.getActiveWorkbook()
    if (!fSheet || !workbook) return null
    const range = fSheet.getRange(ref).getRange()
    return { unitId: workbook.getId(), sheetId: fSheet.getSheetId(), row: range.startRow, column: range.startColumn }
  }

  private setMark(at: CellAt, mark: UnknownMark | null): void {
    const sheetKey = `${at.unitId}|${at.sheetId}`
    let marks = this.options.unknown.get(sheetKey)
    if (!mark) {
      if (!marks?.delete(cellKey(at.row, at.column))) return
    } else {
      if (!marks) this.options.unknown.set(sheetKey, (marks = new Map()))
      marks.set(cellKey(at.row, at.column), mark)
    }
  }

  /** Links cells of one sheet as one undo step: their text becomes the entity's name where it differs. */
  private async link(unitId: string, sheetId: string, links: Array<{ row: number; column: number; entity: LinkedEntity }>): Promise<void> {
    const target = this.targetFor({ unitId, sheetId, row: 0, column: 0 })
    if (!target || !links.length) return
    const values: Record<number, Record<number, { v: string; t: 1 }>> = {}
    const entities: Record<string, LinkedEntity> = {}
    for (const { row, column, entity } of links) {
      if (target.sheet.getCellRaw(row, column)?.v !== entity.display) (values[row] ??= {})[column] = { v: entity.display, t: 1 }
      entities[cellKey(row, column)] = entity
      this.setMark({ unitId, sheetId, row, column }, null)
    }
    await transaction(this.engine, unitId, () => {
      setCells(this.engine, target, values)
      this.store.set(unitId, sheetId, entities)
    })
    this.options.refreshView(unitId, sheetId)
  }

  // ------------------------------------------------------------------ converting

  /** Data > Stocks / Geography on the selected cells. */
  async convertSelection(type: LinkedType): Promise<{ linked: number; unresolved: number }> {
    const target = activeTarget(this.engine)
    const selection = selectionOf(this.engine)
    const none = { linked: 0, unresolved: 0 }
    if (!target || !selection) return none
    const used = usedBounds(target.sheet)
    const cells: Array<{ row: number; column: number; text: string }> = []
    for (let row = selection.startRow; row <= Math.min(selection.endRow, used.endRow); row++) {
      for (let column = selection.startColumn; column <= Math.min(selection.endColumn, used.endColumn); column++) {
        const raw = target.sheet.getCellRaw(row, column)
        if (!raw || raw.f || raw.si || typeof raw.v !== 'string' || !raw.v.trim()) continue
        cells.push({ row, column, text: raw.v })
        if (cells.length > 2000) break
      }
    }
    if (!cells.length) {
      this.notify(`Select cells with text to convert to ${TYPE_LABELS[type]} (company names or tickers for Stocks, country names for Geography).`, 'warning')
      return none
    }
    this.busy = true
    this.changed()
    try {
      const resolved = type === 'geography' ? await this.resolveGeography(cells) : await this.resolveStocks(cells)
      if (!resolved) return none
      const links = resolved.flatMap((item) => (item.entity ? [{ row: item.row, column: item.column, entity: item.entity }] : []))
      await this.link(target.unitId, target.subUnitId, links)
      const unresolved = resolved.filter((item) => !item.entity)
      for (const item of unresolved) this.setMark({ unitId: target.unitId, sheetId: target.subUnitId, row: item.row, column: item.column }, { type, text: item.text })
      if (unresolved.length) {
        this.options.refreshView(target.unitId, target.subUnitId)
        this.enqueue(unresolved.map((item) => ({ unitId: target.unitId, sheetId: target.subUnitId, row: item.row, column: item.column, type, text: item.text, candidates: item.candidates, problem: item.problem })))
        this.openSelector()
      }
      const parts = [links.length ? `Linked ${links.length} cell${links.length === 1 ? '' : 's'} to ${TYPE_LABELS[type]}.` : '']
      if (unresolved.length) parts.push(`${unresolved.length} need${unresolved.length === 1 ? 's' : ''} a choice in the Data Selector.`)
      this.notify(parts.filter(Boolean).join(' '), unresolved.length ? 'warning' : 'success')
      return { linked: links.length, unresolved: unresolved.length }
    } finally {
      this.busy = false
      this.changed()
    }
  }

  private async resolveGeography(cells: Array<{ row: number; column: number; text: string }>) {
    const geo = await import('./geo')
    const now = Date.now()
    return cells.map((cell) => {
      const found = geo.lookupCountry(cell.text)
      return {
        ...cell,
        entity: found.match ? geo.countryEntity(found.match, now) : null,
        candidates: found.candidates.map((country): Candidate => ({ kind: 'geography', id: country.iso3, name: country.name, detail: `${country.capital} · ${country.continent}` })),
        problem: undefined as string | undefined,
      }
    })
  }

  private async resolveStocks(cells: Array<{ row: number; column: number; text: string }>) {
    const texts = [...new Set(cells.map((cell) => cell.text.trim()))]
    const symbolOf = new Map<string, string>()
    const hitsOf = new Map<string, StockHit[]>()
    const toSearch: string[] = []
    for (const text of texts) {
      const shown = DISPLAY_TICKER.exec(text)
      if (shown) symbolOf.set(text, shown[1])
      else toSearch.push(text)
    }
    // A few searches at a time: the server rate-limits calls to the provider.
    for (let i = 0; i < toSearch.length; i += 4) {
      const answers = await Promise.all(toSearch.slice(i, i + 4).map(async (text) => [text, await searchStocks(text, this.fetcher)] as const))
      for (const [text, answer] of answers) {
        if (!answer.ok) {
          if (answer.code === 'not-configured' || answer.code === 'unavailable' || answer.code === 'rate-limited') {
            this.notify(answer.message, 'error')
            return null
          }
          hitsOf.set(text, [])
          continue
        }
        hitsOf.set(text, answer.hits)
        const hit = clearHit(text, answer.hits)
        if (hit) symbolOf.set(text, hit.exchange ? `${hit.exchange}:${hit.symbol}` : hit.symbol)
      }
    }
    const entities = new Map<string, LinkedEntity>()
    const failures = new Map<string, string>()
    const symbols = [...new Set(symbolOf.values())]
    if (symbols.length) {
      const answer = await fetchProfiles(symbols, this.fetcher)
      if (!answer.ok) {
        this.notify(answer.message, 'error')
        return null
      }
      const now = Date.now()
      for (const result of answer.results) {
        if ('profile' in result) entities.set(result.symbol, stockEntity(result.profile, now))
        else failures.set(result.symbol, result.error)
      }
    }
    return cells.map((cell) => {
      const text = cell.text.trim()
      const symbol = symbolOf.get(text)
      const entity = symbol ? entities.get(symbol.toUpperCase()) ?? null : null
      const candidates = (hitsOf.get(text) ?? []).map((hit): Candidate => ({
        kind: 'stock',
        id: hit.exchange ? `${hit.exchange}:${hit.symbol}` : hit.symbol,
        name: hit.name,
        detail: `${hit.exchange ? `${hit.exchange}:` : ''}${hit.symbol}`,
      }))
      return { ...cell, entity, candidates, problem: symbol && !entity ? failures.get(symbol.toUpperCase()) : undefined }
    })
  }

  // ------------------------------------------------------------------ refreshing

  /** Fetches every Stocks cell of a workbook again. Geography comes from the bundled table and does not change. */
  async refresh(options: { interactive?: boolean; unitId?: string } = {}): Promise<{ refreshed: number; failed: number }> {
    const unitId = options.unitId ?? this.api.getActiveWorkbook()?.getId()
    if (!unitId) return { refreshed: 0, failed: 0 }
    const state = this.store.get(unitId)
    const cells: Array<{ sheetId: string; key: string; entity: LinkedEntity }> = []
    for (const [sheetId, entities] of Object.entries(state.sheets)) {
      for (const [key, entity] of Object.entries(entities)) if (entity.type === 'stock') cells.push({ sheetId, key, entity })
    }
    if (!cells.length) {
      if (options.interactive) this.notify('This workbook has no Stocks cells to refresh. Geography data is bundled with the app and does not change.', 'info')
      return { refreshed: 0, failed: 0 }
    }
    const answer = await fetchProfiles(cells.map((cell) => cell.entity.id), this.fetcher)
    if (!answer.ok) {
      if (options.interactive) this.notify(`Stocks were not refreshed: ${answer.message}`, 'error')
      return { refreshed: 0, failed: cells.length }
    }
    const now = Date.now()
    const fresh = new Map(answer.results.flatMap((result) => ('profile' in result ? [[result.symbol, result.profile] as const] : [])))
    const bySheet = new Map<string, Record<string, LinkedEntity>>()
    let failed = 0
    for (const cell of cells) {
      const profile = fresh.get(cell.entity.id.toUpperCase())
      if (!profile) {
        failed++
        continue
      }
      // The cell keeps its text: a renamed company would otherwise change cells under the user's feet.
      const next = { ...stockEntity(profile, now), display: cell.entity.display }
      let sheet = bySheet.get(cell.sheetId)
      if (!sheet) bySheet.set(cell.sheetId, (sheet = {}))
      sheet[cell.key] = next
    }
    let refreshed = 0
    for (const [sheetId, entities] of bySheet) {
      // Not an undo step of its own (Excel's refresh is not undoable either), but the workbook is changed.
      this.store.set(unitId, sheetId, entities, { undoable: false })
      refreshed += Object.keys(entities).length
    }
    if (options.interactive) this.notify(failed ? `Refreshed ${refreshed} Stocks cell${refreshed === 1 ? '' : 's'}; ${failed} could not be refreshed.` : `Refreshed ${refreshed} Stocks cell${refreshed === 1 ? '' : 's'}.`, failed ? 'warning' : 'success')
    return { refreshed, failed }
  }

  // ------------------------------------------------------------------ card and Insert Data

  openCard(at: CellAt): boolean {
    if (!this.entityAt(at)) {
      this.notify('Select a linked cell first (Data > Stocks or Data > Geography).', 'warning')
      return false
    }
    this.closeCard()
    this.hideButton()
    this.card = at
    this.cardPopup = this.attach(at, this.options.components.card)
    this.changed()
    return true
  }

  openCardAtSelection(): boolean {
    const at = this.activeCell()
    return at ? this.openCard(at) : false
  }

  openCardByRef(ref?: string): boolean {
    const at = this.cellByRef(ref)
    return at ? this.openCard(at) : false
  }

  closeCard(): void {
    const popup = this.cardPopup
    this.cardPopup = null
    if (popup) setTimeout(() => popup.dispose(), 0)
    if (this.card) {
      this.card = null
      this.changed()
    }
  }

  private attach(at: CellAt, componentKey: string): IDisposable | null {
    try {
      return this.api.getWorkbook(at.unitId)?.getSheetBySheetId(at.sheetId)?.getRange(at.row, at.column).attachPopup({ componentKey, direction: 'horizontal' }) ?? null
    } catch {
      return null
    }
  }

  private hideButton(): void {
    const popup = this.buttonPopup
    this.buttonPopup = null
    if (popup) setTimeout(() => popup.dispose(), 0)
    if (this.button) {
      this.button = null
      this.insertMenuOpen = false
      this.changed()
    }
  }

  /** The selection moved: the Insert Data button follows a single selected linked cell; the card closes elsewhere. */
  selectionChanged(): void {
    const at = this.activeCell()
    const range = selectionOf(this.engine)
    const single = !!range && range.startRow === range.endRow && range.startColumn === range.endColumn
    if (this.card && !sameCell(this.card, at)) this.closeCard()
    const linked = single && at && this.entityAt(at)
    if (!linked) {
      this.hideButton()
      return
    }
    if (this.card || sameCell(this.button, at)) return
    this.hideButton()
    this.button = at
    this.buttonPopup = this.attach(at, this.options.components.button)
    this.changed()
  }

  openInsertMenuAtSelection(): boolean {
    const at = this.activeCell()
    if (!at || !this.entityAt(at)) {
      this.notify('Select a linked cell first (Data > Stocks or Data > Geography).', 'warning')
      return false
    }
    if (!sameCell(this.button, at)) {
      this.closeCard()
      this.hideButton()
      this.button = at
      this.buttonPopup = this.attach(at, this.options.components.button)
    }
    this.insertMenuOpen = true
    this.changed()
    return true
  }

  setInsertMenu(open: boolean): void {
    this.insertMenuOpen = open
    this.changed()
  }

  /**
   * Writes `=A2.Field` into the next empty cell to the right of a linked cell (one undo step).
   * Returns the address written, or null.
   */
  async insertField(at: CellAt, field: string): Promise<string | null> {
    const entity = this.entityAt(at)
    const target = this.targetFor(at)
    if (!entity || !target) return null
    const def = findField(entity.type, field)
    const name = def?.name ?? field
    let column = at.column + 1
    const limit = target.sheet.getColumnCount()
    for (; column < limit; column++) {
      const raw = target.sheet.getCellRaw(at.row, column)
      if (!raw || ((raw.v === undefined || raw.v === null || raw.v === '') && !raw.f && !raw.si)) break
    }
    if (column >= limit) {
      this.notify('There is no empty cell to the right of this one.', 'warning')
      return null
    }
    const formula = `=${columnName(at.column)}${at.row + 1}.${fieldReference(name)}`
    const cell = { ...formulaCell(formula), ...(def?.format ? { s: { n: { pattern: def.format } } } : {}) }
    await transaction(this.engine, at.unitId, () => setCells(this.engine, target, { [at.row]: { [column]: cell } }))
    return `${columnName(column)}${at.row + 1}`
  }

  async insertFieldByRef(ref: string, field: string): Promise<string | null> {
    const at = this.cellByRef(ref)
    return at ? this.insertField(at, field) : null
  }

  entityByRef(ref: string): LinkedEntity | null {
    const at = this.cellByRef(ref)
    return at ? this.entityAt(at) : null
  }

  // ------------------------------------------------------------------ Data Selector

  private enqueue(items: SelectorItem[]): void {
    for (const item of items) {
      this.queue = this.queue.filter((queued) => !sameCell(queued, item))
      this.queue.push(item)
    }
    this.changed()
  }

  /** Opens the Data Selector; with a "?" cell, that cell comes first. */
  openSelector(at?: CellAt): void {
    if (at) {
      const mark = this.options.unknown.get(`${at.unitId}|${at.sheetId}`)?.get(cellKey(at.row, at.column))
      if (mark && !this.queue.some((item) => sameCell(item, at))) this.queue.unshift({ ...at, type: mark.type, text: mark.text, candidates: [] })
      else if (mark) this.queue = [...this.queue.filter((item) => sameCell(item, at)), ...this.queue.filter((item) => !sameCell(item, at))]
      this.changed()
    }
    if (this.sidebar) return
    this.sidebar = this.api.openSidebar({
      id: 'linked-data-selector',
      header: { title: 'Data Selector' },
      children: { label: this.options.components.selector },
      width: 340,
      onClose: () => {
        this.sidebar = null
      },
    })
  }

  closeSelector(): void {
    const sidebar = this.sidebar
    this.sidebar = null
    sidebar?.dispose()
  }

  selectorState(): Array<Pick<SelectorItem, 'row' | 'column' | 'text' | 'type'> & { candidates: string[] }> {
    return this.queue.map((item) => ({ row: item.row, column: item.column, text: item.text, type: item.type, candidates: item.candidates.map((c) => c.name) }))
  }

  /** Searches again for the first item in the queue with other text. */
  async search(item: SelectorItem, query: string): Promise<Candidate[]> {
    if (item.type === 'geography') {
      const geo = await import('./geo')
      const found = geo.lookupCountry(query)
      return [...(found.match ? [found.match] : []), ...found.candidates].map((country) => ({ kind: 'geography', id: country.iso3, name: country.name, detail: `${country.capital} · ${country.continent}` }))
    }
    const answer = await searchStocks(query, this.fetcher)
    if (!answer.ok) throw new Error(answer.message)
    return answer.hits.map((hit) => ({ kind: 'stock', id: hit.exchange ? `${hit.exchange}:${hit.symbol}` : hit.symbol, name: hit.name, detail: `${hit.exchange ? `${hit.exchange}:` : ''}${hit.symbol}` }))
  }

  /** Links a queued cell to the candidate a person picked. */
  async choose(item: SelectorItem, candidate: Candidate): Promise<boolean> {
    if (this.valueAt(item) !== item.text) {
      this.notify('That cell has changed since it was converted; it was left as it is.', 'warning')
      this.skip(item)
      return false
    }
    let entity: LinkedEntity | null = null
    if (candidate.kind === 'geography') {
      const geo = await import('./geo')
      const country = geo.countryById(candidate.id)
      entity = country ? geo.countryEntity(country) : null
    } else {
      const answer = await fetchProfiles([candidate.id], this.fetcher)
      if (!answer.ok) {
        this.notify(answer.message, 'error')
        return false
      }
      const result = answer.results[0]
      if (result && 'profile' in result) entity = stockEntity(result.profile)
      else {
        this.notify(result && 'error' in result ? result.error : 'No data for that symbol.', 'warning')
        return false
      }
    }
    if (!entity) return false
    await this.link(item.unitId, item.sheetId, [{ row: item.row, column: item.column, entity }])
    this.queue = this.queue.filter((queued) => !sameCell(queued, item))
    this.changed()
    if (!this.queue.length) this.closeSelector()
    return true
  }

  /** Leaves a cell as it is (it keeps its "?"). */
  skip(item: SelectorItem): void {
    this.queue = this.queue.filter((queued) => !sameCell(queued, item))
    this.changed()
    if (!this.queue.length) this.closeSelector()
  }

  /** Selects a queued cell so the person sees what is being asked about. */
  reveal(item: SelectorItem): void {
    this.api.getWorkbook(item.unitId)?.getSheetBySheetId(item.sheetId)?.getRange(item.row, item.column).activate()
  }

  dispose(): void {
    this.closeCard()
    this.hideButton()
    this.closeSelector()
    this.offStore()
    this.listeners.clear()
    if (current === this) current = null
  }
}

// ---------------------------------------------------------------------- formatting

const SERIAL_EPOCH = Date.UTC(1899, 11, 30)

/** A field value as the card shows it. */
export function formatField(value: FieldValue, def: FieldDef | null, entity: LinkedEntity): string {
  if (value === null || value === '') return '—'
  if (typeof value === 'string') return value
  const kind = def?.kind ?? 'number'
  if (kind === 'percent') return `${(value * 100).toFixed(2)}%`
  if (kind === 'money') {
    const currency = typeof entity.fields['Currency'] === 'string' ? ` ${entity.fields['Currency']}` : ''
    return `${value.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}${currency}`
  }
  if (kind === 'datetime') {
    const date = new Date(SERIAL_EPOCH + value * 86_400_000)
    return Number.isFinite(date.getTime()) ? `${date.toISOString().slice(0, 16).replace('T', ' ')} UTC` : String(value)
  }
  if (def?.name === 'Area') return `${value.toLocaleString('en-US')} km²`
  if (def?.name === 'Calling code') return `+${value}`
  return value.toLocaleString('en-US', { maximumFractionDigits: 2 })
}

// ---------------------------------------------------------------------- React parts

function useController(): LinkedController | null {
  const controller = current
  useSyncExternalStore(controller?.subscribe ?? (() => () => {}), controller?.getVersion ?? (() => 0))
  return controller
}

function useOutsideClose(open: boolean, box: React.RefObject<HTMLElement | null>, close: () => void): void {
  useEffect(() => {
    if (!open) return
    const onDown = (event: MouseEvent) => {
      if (box.current && !box.current.contains(event.target as Node)) close()
    }
    const onKey = (event: KeyboardEvent) => {
      if (event.key === 'Escape') close()
    }
    window.addEventListener('mousedown', onDown, true)
    window.addEventListener('keydown', onKey, true)
    return () => {
      window.removeEventListener('mousedown', onDown, true)
      window.removeEventListener('keydown', onKey, true)
    }
  }, [open, box, close])
}

function TypeGlyph({ type }: { type: LinkedType }) {
  return type === 'stock'
    ? <svg viewBox="0 0 16 16" width="16" height="16" aria-hidden="true"><path d="M3.5 14.5v-12h6v12M9.5 6.5h3v8M2 14.5h12M5.5 5h2M5.5 8h2M5.5 11h2" fill="none" stroke="currentColor" strokeWidth="1.2" strokeLinecap="round" /></svg>
    : <svg viewBox="0 0 16 16" width="16" height="16" aria-hidden="true"><path d="M8 14.5s4.5-4.2 4.5-7.5a4.5 4.5 0 0 0-9 0c0 3.3 4.5 7.5 4.5 7.5z" fill="none" stroke="currentColor" strokeWidth="1.2" /><circle cx="8" cy="7" r="1.6" fill="currentColor" /></svg>
}

/** The card: every field of the linked cell, each with Insert. */
export function LinkedCardPopup() {
  const controller = useController()
  const box = useRef<HTMLDivElement>(null)
  const [inserted, setInserted] = useState<string | null>(null)
  const at = controller?.card ?? null
  const entity = at && controller ? controller.entityAt(at) : null
  useOutsideClose(!!entity, box, () => controller?.closeCard())
  if (!controller || !at || !entity) return null
  const fields = entityFields(entity)
  const ref = `${columnName(at.column)}${at.row + 1}`
  return (
    <div className="ld-card" ref={box} role="dialog" aria-label={`${entity.display} card`} data-linked-card="" onMouseDown={(event) => event.stopPropagation()}>
      <div className="ld-card__head">
        <span className={`ld-card__glyph ld-card__glyph--${entity.type}`}><TypeGlyph type={entity.type} /></span>
        <div className="ld-card__title">
          <strong>{entity.display}</strong>
          <span>{TYPE_LABELS[entity.type]} · {ref}</span>
        </div>
        <button type="button" className="ld-icon-button" aria-label="Close card" onClick={() => controller.closeCard()}>×</button>
      </div>
      <dl className="ld-card__fields">
        {fields.map(({ name, value, def }) => (
          <div className="ld-card__row" key={name}>
            <dt>{name}</dt>
            <dd>{formatField(value, def, entity)}</dd>
            <button
              type="button"
              className="ld-insert"
              title={`Insert =${ref}.${fieldReference(name)} in the next empty cell to the right`}
              aria-label={`Insert ${name}`}
              onClick={() => void controller.insertField(at, name).then((address) => setInserted(address ? `${name} → ${address}` : null))}
            >Insert</button>
          </div>
        ))}
      </dl>
      <div className="ld-card__foot">
        {inserted && <div className="ld-card__done" role="status">Inserted {inserted}</div>}
        <div>Source: {entity.source ?? 'unknown'}</div>
        <div>{entity.type === 'stock' ? `Last trade: ${entity.asOf ?? '—'} · fetched ${new Date(entity.fetchedAt).toLocaleString()}` : `As of ${entity.asOf ?? '—'}`}</div>
        {entity.type === 'stock' && <button type="button" className="ld-link-button" onClick={() => void controller.refresh({ interactive: true })}>Refresh</button>}
      </div>
    </div>
  )
}

/** The small button beside a selected linked cell, with its list of fields. */
export function InsertDataPopup() {
  const controller = useController()
  const box = useRef<HTMLDivElement>(null)
  const at = controller?.button ?? null
  const entity = at && controller ? controller.entityAt(at) : null
  const open = !!controller?.insertMenuOpen
  useOutsideClose(open, box, () => controller?.setInsertMenu(false))
  if (!controller || !at || !entity) return null
  return (
    <div className="ld-insert-wrap" ref={box} onMouseDown={(event) => event.stopPropagation()}>
      <button type="button" className="ld-insert-button" aria-haspopup="menu" aria-expanded={open} title="Insert Data: put a field of this cell next to it" aria-label="Insert Data" onClick={() => controller.setInsertMenu(!open)}>
        <svg viewBox="0 0 16 16" width="14" height="14" aria-hidden="true"><rect x="2" y="2" width="12" height="12" rx="2" fill="none" stroke="currentColor" strokeWidth="1.2" /><path d="M8 5v6M5 8h6" stroke="currentColor" strokeWidth="1.4" strokeLinecap="round" /></svg>
      </button>
      {open && (
        <div className="ld-menu" role="menu" aria-label="Insert Data">
          <div className="ld-menu__title">{entity.display}</div>
          {entityFields(entity).map(({ name }) => (
            <button key={name} type="button" role="menuitem" className="ld-menu__item" onClick={() => { controller.setInsertMenu(false); void controller.insertField(at, name) }}>{name}</button>
          ))}
          <div className="ld-menu__sep" role="separator" />
          <button type="button" role="menuitem" className="ld-menu__item" onClick={() => { controller.setInsertMenu(false); controller.openCard(at) }}>Show card</button>
        </div>
      )}
    </div>
  )
}

/** The Data Selector side panel: the cells that need a choice, one at a time. */
export function DataSelectorPanel() {
  const controller = useController()
  const item = controller?.queue[0] ?? null
  const [query, setQuery] = useState('')
  const [results, setResults] = useState<Candidate[] | null>(null)
  const [message, setMessage] = useState<string | null>(null)
  const [working, setWorking] = useState(false)
  const itemKey = item ? `${item.unitId}|${item.sheetId}|${item.row}|${item.column}` : ''
  useEffect(() => {
    setQuery(item?.text ?? '')
    setResults(null)
    setMessage(item?.problem ?? null)
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [itemKey])
  if (!controller) return null
  if (!item) return <div className="ld-selector"><p className="ld-muted">Nothing to choose: every converted cell is linked. Cells marked “?” can be sent here by clicking their icon.</p></div>
  const shown = results ?? item.candidates
  const run = async () => {
    setWorking(true)
    setMessage(null)
    try {
      const found = await controller.search(item, query)
      setResults(found)
      if (!found.length) setMessage('No matches. Try other words, or a ticker for Stocks.')
    } catch (error) {
      setMessage(error instanceof Error ? error.message : String(error))
    } finally {
      setWorking(false)
    }
  }
  return (
    <div className="ld-selector" data-linked-selector="">
      <div className="ld-selector__cell">
        {/* Selecting the cell is left to the person: moving the selection by itself would send their typing elsewhere. */}
        <button type="button" className="ld-selector__goto" title="Select this cell" onClick={() => controller.reveal(item)}>{columnName(item.column)}{item.row + 1} · {TYPE_LABELS[item.type]}</button>
        <strong>“{item.text}”</strong>
        {controller.queue.length > 1 && <span className="ld-muted">{controller.queue.length - 1} more after this one</span>}
      </div>
      <form className="ld-selector__search" onSubmit={(event) => { event.preventDefault(); void run() }}>
        <input aria-label="Search" value={query} onChange={(event) => setQuery(event.target.value)} />
        <button type="submit" disabled={working || !query.trim()}>Search</button>
      </form>
      {message && <p className="ld-selector__message" role="status">{message}</p>}
      <ul className="ld-selector__list" aria-label="Candidates">
        {shown.map((candidate) => (
          <li key={candidate.id}>
            <div>
              <strong>{candidate.name}</strong>
              <span className="ld-muted">{candidate.detail}</span>
            </div>
            <button type="button" aria-label={`Select ${candidate.name}`} disabled={working} onClick={() => { setWorking(true); void controller.choose(item, candidate).finally(() => setWorking(false)) }}>Select</button>
          </li>
        ))}
        {!shown.length && !message && <li className="ld-muted">No candidates. Search with other words.</li>}
      </ul>
      <div className="ld-selector__actions">
        <button type="button" onClick={() => controller.skip(item)}>Skip (leave as text)</button>
      </div>
    </div>
  )
}

