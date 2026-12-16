/**
 * Budget collection on the Univer side: the `SHEET_FIN_BUDGETS_PLUGIN` store, setting a budget up,
 * defining sections, issuing owner templates, checking and merging returned files, approving,
 * rejecting, locking — each change ONE undo step that also rewrites the "Budget Status" sheet.
 *
 * No UI imports: runs headless in tests (tests/finance/budgets.test.ts). Files are built as
 * workbook data here; encoding and saving them is the caller's (./files.ts).
 */
import type { ICellData, Injector, IStyleData, IWorkbookData, Nullable, Workbook, Worksheet } from '@univerjs/presets'
import { ICommandService, IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { AUDIT_MUTATION, AUDIT_TRAIL_RESOURCE, isTracking, readAuditState } from '../../audit-trail/model'
import { getCollab } from '../../collab/current'
import { quoteSheet } from '../../refs/mover'
import type { KeyedResourceStore } from '../../util/keyed-resource'
import { readResource } from '../../workbook/resources'
import { emptySheet, protectionAttrs, type ProtectionState, readProtection } from '../../workbook/protection/model'
import { freeSheetName } from '../blocks/common'
import { cellStyle } from '../templates/builder'
import { listTimelines, resolveTimeline, type ResolvedTimeline } from '../timeline/api'
import { headerCells, HEADER_HEIGHT } from '../timeline/header'
import { timelineForCell } from '../timeline/model'
import {
  a1, type Area, areaA1, BUDGETS_RESOURCE, type BudgetInfo, type BudgetView, canApprove, canLock, canReject, canUnlock, checkSubmission, cleanText,
  type IssuedTemplate, LIMITS, type Manifest, newBudgetId, newSectionId, newToken, NOT_SECURITY, parseAreaA1, planTemplate, progress,
  type ReturnedFile, type Section, sha256, STATUS_SHEET, STATUS_TEXT, structureOf, subtractAreas, type SubmissionCheck,
  type TemplateSectionSource, TEMPLATE_SHEET, WHOLE_SHEET, type Who,
} from './model'
import { type CellGrid, oneStep, type OneStep } from './steps'
import { createBudgetStore } from './store'

const PROTECTION_RESOURCE = 'SHEET_EXCEL_PROTECTION_PLUGIN'
const SET_PROTECTION_MUTATION = 'workbook.mutation.set-protection'

export interface SectionInput {
  name: string
  owner: string
  sheetId: string
  area: Area
  due?: string
  referenceRows?: number[]
}

export interface TemplateFile {
  owner: string
  token: string
  /** Suggested file name without extension. */
  baseName: string
  workbook: IWorkbookData
  sectionIds: string[]
}

const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)
const DATE = /^\d{4}-\d{2}-\d{2}$/

/** The person acting now: the collaboration identity, else "You". */
export function currentWho(): Who {
  const user = getCollab()?.state.user
  return user ? { id: user.id, name: user.name } : { name: 'You' }
}

function stamp(ms: number): string {
  const d = new Date(ms)
  const p = (n: number) => String(n).padStart(2, '0')
  return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())} ${p(d.getHours())}:${p(d.getMinutes())}`
}

const fileSafe = (text: string) => text.replace(/[^A-Za-z0-9 _.-]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, 60) || 'Owner'

export class BudgetService {
  readonly store: KeyedResourceStore<unknown>
  private readonly ownStore: boolean

  /** `store`: the eager one (./store.ts) when the app runs; tests let the service make its own. */
  constructor(private readonly injector: Injector, private readonly options: { who?: () => Who; now?: () => number; store?: KeyedResourceStore<unknown> } = {}) {
    this.ownStore = !options.store
    this.store = options.store ?? createBudgetStore(injector)
  }

  dispose(): void {
    if (this.ownStore) this.store.dispose()
  }

  private now(): number {
    return this.options.now?.() ?? Date.now()
  }

  private who(): Who {
    return this.options.who?.() ?? currentWho()
  }

  // ------------------------------------------------------------------ reading

  budget(unitId: string): BudgetInfo | null {
    return (this.store.get(unitId, 'budget') as BudgetInfo | null) ?? null
  }

  manifest(unitId: string): Manifest | null {
    return (this.store.get(unitId, 'manifest') as Manifest | null) ?? null
  }

  sections(unitId: string): Section[] {
    return this.store.list(unitId).filter(([key]) => key.startsWith('section:')).map(([, value]) => value as Section)
  }

  section(unitId: string, id: string): Section | null {
    return (this.store.get(unitId, `section:${id}`) as Section | null) ?? null
  }

  issued(unitId: string): Map<string, IssuedTemplate> {
    return new Map(this.store.list(unitId).filter(([key]) => key.startsWith('template:')).map(([, value]) => [(value as IssuedTemplate).token, value as IssuedTemplate]))
  }

  private workbook(unitId: string): Workbook {
    const workbook = this.injector.get(IUniverInstanceService).getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET)
    if (!workbook) throw new Error('The workbook is not open.')
    return workbook
  }

  private sheet(unitId: string, sheetId: string): Worksheet {
    const sheet = this.workbook(unitId).getSheetBySheetId(sheetId)
    if (!sheet) throw new Error('A budget sheet no longer exists.')
    return sheet
  }

  /** The timeline over a section's columns, or null. */
  timelineOf(unitId: string, sheetId: string, area: Area): ResolvedTimeline | null {
    const all = listTimelines(unitId)
    const timeline = timelineForCell(all, sheetId, area.startRow, area.startColumn)
    if (!timeline || timeline.sheetId !== sheetId) return null
    return resolveTimeline(timeline)
  }

  // ------------------------------------------------------------------ setting up

  /** Makes this workbook a budget (or renames it) and writes the status sheet: one undo step. */
  async setUp(unitId: string, name: string): Promise<BudgetInfo> {
    const clean = cleanText(name, 80) || 'Budget'
    const before = this.budget(unitId)
    const budget: BudgetInfo = before ? { ...before, name: clean } : { id: newBudgetId(), name: clean, createdAt: this.now() }
    await oneStep(this.injector, unitId, before ? `Rename budget ${clean}` : `Set up budget ${clean}`, (step) => {
      this.store.set(unitId, 'budget', budget)
      this.writeStatus(step)
    })
    return this.budget(unitId)!
  }

  /** Why a section cannot be added (or changed, as `id`), or null. */
  sectionProblem(unitId: string, input: SectionInput, id?: string): string | null {
    if (!this.budget(unitId)) return 'Set up the budget first (Finance › Budget › Set Up Budget…).'
    if (!cleanText(input.name)) return 'Name the section.'
    if (!cleanText(input.owner)) return 'Name the section’s owner.'
    if (input.due && !DATE.test(input.due)) return 'Write the due date as YYYY-MM-DD.'
    const workbook = this.workbook(unitId)
    const sheet = workbook.getSheetBySheetId(input.sheetId)
    if (!sheet) return 'That sheet no longer exists.'
    const a = input.area
    if (a.endRow - a.startRow + 1 > LIMITS.rows) return `A section can have at most ${LIMITS.rows} rows.`
    const timeline = this.timelineOf(unitId, input.sheetId, a)
    if (!timeline) return 'A section must be rows under a timeline (Finance › Timeline): select input rows in its period columns.'
    if (a.startRow < timeline.firstFreeRow) return 'A section must be below the timeline’s header rows.'
    if (timeline.periodAt(a.startColumn) === null || timeline.periodAt(a.endColumn) === null) return `A section's columns must be the timeline's period columns (${timeline.letter(0)} to ${timeline.letter(timeline.periods.length - 1)}).`
    const others = this.sections(unitId).filter((s) => s.id !== id && s.sheetId === input.sheetId)
    const clash = others.find((s) => !(s.area.endRow < a.startRow || s.area.startRow > a.endRow || s.area.endColumn < a.startColumn || s.area.startColumn > a.endColumn))
    if (clash) return `This overlaps the section “${clash.name}”.`
    if (this.sections(unitId).length >= LIMITS.sections && !id) return `A budget can have at most ${LIMITS.sections} sections.`
    for (const r of input.referenceRows ?? []) if (r >= a.startRow && r <= a.endRow) return 'Reference rows must be outside the section’s own rows.'
    return null
  }

  async addSection(unitId: string, input: SectionInput): Promise<Section> {
    const problem = this.sectionProblem(unitId, input)
    if (problem) throw new Error(problem)
    const timeline = this.timelineOf(unitId, input.sheetId, input.area)!
    const section: Section = {
      id: newSectionId(),
      name: cleanText(input.name, 80),
      owner: cleanText(input.owner, 80),
      sheetId: input.sheetId,
      area: { ...input.area },
      timelineId: timeline.timeline.id,
      status: 'not-sent',
      history: [],
      ...(input.due ? { due: input.due } : {}),
      ...(input.referenceRows?.length ? { referenceRows: [...input.referenceRows] } : {}),
    }
    await oneStep(this.injector, unitId, `Add budget section ${section.name}`, (step) => {
      this.store.set(unitId, `section:${section.id}`, section)
      this.writeStatus(step)
    })
    return section
  }

  async updateSection(unitId: string, id: string, changes: Partial<SectionInput>): Promise<Section> {
    const old = this.section(unitId, id)
    if (!old) throw new Error('That section no longer exists.')
    const input: SectionInput = { name: changes.name ?? old.name, owner: changes.owner ?? old.owner, sheetId: old.sheetId, area: changes.area ?? old.area, due: 'due' in changes ? changes.due : old.due, referenceRows: changes.referenceRows ?? old.referenceRows }
    const problem = this.sectionProblem(unitId, input, id)
    if (problem) throw new Error(problem)
    if (old.status === 'locked' && changes.area) throw new Error(`“${old.name}” is locked; unlock it before changing its cells.`)
    const next: Section = { ...old, name: cleanText(input.name, 80), owner: cleanText(input.owner, 80), area: { ...input.area } }
    if (input.due) next.due = input.due
    else delete next.due
    if (input.referenceRows?.length) next.referenceRows = [...input.referenceRows]
    else delete next.referenceRows
    await oneStep(this.injector, unitId, `Edit budget section ${next.name}`, (step) => {
      this.store.set(unitId, `section:${id}`, next)
      this.writeStatus(step)
    })
    return next
  }

  async removeSection(unitId: string, id: string): Promise<void> {
    const old = this.section(unitId, id)
    if (!old) return
    await oneStep(this.injector, unitId, `Remove budget section ${old.name}`, (step) => {
      this.store.set(unitId, `section:${id}`, null)
      if (old.status === 'locked') this.applyProtection(step, old.sheetId)
      this.writeStatus(step)
    })
  }

  // ------------------------------------------------------------------ owner templates

  /** Owners with at least one section. */
  owners(unitId: string): string[] {
    const seen = new Map<string, string>()
    for (const s of this.sections(unitId)) if (!seen.has(s.owner.toLowerCase())) seen.set(s.owner.toLowerCase(), s.owner)
    return [...seen.values()]
  }

  /**
   * Builds each owner's template (workbook data), records what was issued, and marks the sections
   * Sent: one undo step. `owners` limits it to some owners (default all).
   */
  async createTemplates(unitId: string, owners?: string[]): Promise<TemplateFile[]> {
    const budget = this.budget(unitId)
    if (!budget) throw new Error('Set up the budget first (Finance › Budget › Set Up Budget…).')
    const wanted = new Set((owners ?? this.owners(unitId)).map((o) => o.toLowerCase()))
    const groups = new Map<string, Section[]>()
    for (const s of this.sections(unitId)) {
      if (!wanted.has(s.owner.toLowerCase())) continue
      if (s.status === 'locked') continue
      const key = s.owner.toLowerCase()
      groups.set(key, [...(groups.get(key) ?? []), s])
    }
    if (!groups.size) throw new Error('There are no unlocked sections for those owners.')
    const files: TemplateFile[] = []
    const issued: IssuedTemplate[] = []
    for (const sections of groups.values()) {
      const owner = sections[0].owner
      const token = newToken()
      const createdAt = this.now()
      const plan = planTemplate({ budget, owner, token, createdAt, sections: sections.map((s) => this.templateSource(unitId, s)), styles: TEMPLATE_STYLES })
      const sheetId = 'budget-input'
      const read = (row: number, column: number) => plan.cells[row]?.[column] ?? null
      const hash = await sha256(structureOf(budget.id, TEMPLATE_SHEET, plan.layouts, read))
      const manifest: Manifest = { kind: 'budget-template', version: 1, budgetId: budget.id, budgetName: budget.name, owner, sectionIds: sections.map((s) => s.id), hash, token, createdAt, note: NOT_SECURITY }
      const record: IssuedTemplate = { token, owner, sectionIds: manifest.sectionIds, hash, createdAt, sheetName: TEMPLATE_SHEET, sections: plan.layouts, locked: plan.locked }
      issued.push(record)
      const protection: ProtectionState = {
        version: 1,
        sheets: { [sheetId]: { ...emptySheet(), attrs: protectionAttrs({ formatColumns: true }), unlocked: plan.unlocked } },
        workbook: { lockStructure: '1' },
      }
      const workbook: IWorkbookData = {
        id: `budget-template-${token.slice(0, 8)}`,
        name: `${budget.name} - ${owner}`,
        appVersion: '',
        locale: 'enUS' as IWorkbookData['locale'],
        styles: {},
        sheetOrder: [sheetId],
        sheets: {
          [sheetId]: {
            id: sheetId,
            name: TEMPLATE_SHEET,
            rowCount: Math.max(60, plan.lastRow + 20),
            columnCount: Math.max(20, plan.lastColumn + 4),
            cellData: plan.cells as IWorkbookData['sheets'][string]['cellData'],
            columnData: { 0: { w: 240 }, ...Object.fromEntries(Array.from({ length: plan.lastColumn }, (_, i) => [i + 1, { w: 96 }])) },
          } as IWorkbookData['sheets'][string],
        },
        resources: [
          { name: BUDGETS_RESOURCE, data: JSON.stringify({ version: 1, items: { manifest } }) },
          { name: PROTECTION_RESOURCE, data: JSON.stringify(protection) },
        ],
      } as IWorkbookData
      files.push({ owner, token, baseName: `${fileSafe(budget.name)} - ${fileSafe(owner)}`, workbook, sectionIds: manifest.sectionIds })
    }
    await oneStep(this.injector, unitId, `Create budget templates (${files.length})`, (step) => {
      // Keep the newest templates; the oldest issued ones are forgotten past the cap.
      const all = [...this.issued(unitId).values()].sort((a, b) => a.createdAt - b.createdAt)
      const overflow = all.length + issued.length - LIMITS.templates
      for (const old of all.slice(0, Math.max(0, overflow))) this.store.set(unitId, `template:${old.token}`, null)
      for (const record of issued) this.store.set(unitId, `template:${record.token}`, record)
      for (const file of files) {
        for (const id of file.sectionIds) {
          const s = this.section(unitId, id)
          if (!s) continue
          this.store.set(unitId, `section:${id}`, { ...s, status: s.status === 'not-sent' ? 'sent' : s.status, sentAt: this.now() })
        }
      }
      this.writeStatus(step)
    })
    return files
  }

  private templateSource(unitId: string, section: Section): TemplateSectionSource {
    const workbook = this.workbook(unitId)
    const sheet = this.sheet(unitId, section.sheetId)
    const timeline = this.timelineOf(unitId, section.sheetId, section.area)
    if (!timeline) throw new Error(`The section “${section.name}” is no longer under a timeline.`)
    const columns: number[] = []
    for (let c = section.area.startColumn; c <= section.area.endColumn; c++) columns.push(c)
    const labelColumn = timeline.timeline.anchor.column
    const header = headerCells(timeline.timeline)
    const top = timeline.timeline.anchor.row
    const headerRows = Array.from({ length: HEADER_HEIGHT }, (_, i) => ({
      label: String(header[top + i]?.[labelColumn]?.v ?? ''),
      cells: columns.map((c) => {
        const cell = header[top + i]?.[c]
        return cell ? { v: cell.v, t: cell.t, s: cell.s as IStyleData } : null
      }),
    }))
    const styleOf = (cell: Nullable<ICellData>): IStyleData | null => {
      if (!cell?.s) return null
      return typeof cell.s === 'string' ? (workbook.getStyles().get(cell.s) as IStyleData | undefined) ?? null : (cell.s as IStyleData)
    }
    const formatOf = (cell: Nullable<ICellData>) => styleOf(cell)?.n?.pattern || undefined
    const valueOf = (cell: Nullable<ICellData>): number | string | null => {
      const v = cell?.v
      if (typeof v === 'number') return Number.isFinite(v) ? v : null
      if (typeof v === 'string') return v.slice(0, 200) || null
      if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
      return null
    }
    const labelAt = (row: number) => cleanText(String(sheet.getCellRaw(row, labelColumn)?.v ?? ''), 200)
    const reference = (section.referenceRows ?? []).map((row) => ({
      label: labelAt(row) || `Row ${row + 1}`,
      values: columns.map((c) => valueOf(sheet.getCellRaw(row, c))),
      format: formatOf(sheet.getCellRaw(row, columns[0])),
    }))
    const rows: TemplateSectionSource['rows'] = []
    for (let row = section.area.startRow; row <= section.area.endRow; row++) {
      rows.push({
        budgetRow: row,
        label: labelAt(row) || `Row ${row + 1}`,
        cells: columns.map((c) => {
          const cell = sheet.getCellRaw(row, c)
          const formula = !!(cell?.f || cell?.si)
          return { value: formula || typeof cell?.v === 'number' ? valueOf(cell) : null, formula, format: formatOf(cell) }
        }),
      })
    }
    return { section, sheetName: sheet.getName(), columns, header: headerRows, periodHeader: 2, reference, rows }
  }

  // ------------------------------------------------------------------ returned files

  /** What a returned file holds, from its decoded workbook data (untrusted). */
  static returnedFile(name: string, data: Partial<IWorkbookData>): ReturnedFile {
    const resource = (data.resources ?? []).find((r) => r?.name === BUDGETS_RESOURCE)
    let manifest: unknown
    if (resource && typeof resource.data === 'string' && resource.data.length < 4_000_000) {
      try {
        const parsed = JSON.parse(resource.data) as unknown
        manifest = isObject(parsed) && isObject(parsed.items) ? parsed.items.manifest : undefined
      } catch {
        manifest = null
      }
    }
    const sheets = isObject(data.sheets) ? Object.values(data.sheets) : []
    const cellsOf = (sheetName: string) => {
      const sheet = sheets.find((s) => isObject(s) && typeof s.name === 'string' && s.name.trim().toLowerCase() === sheetName.toLowerCase())
      if (!sheet) return null
      return (isObject(sheet.cellData) ? sheet.cellData : {}) as Record<string, Record<string, ICellData>>
    }
    return {
      name: cleanText(name, 120) || 'file',
      manifest,
      sheet: (sheetName) => {
        const cells = cellsOf(sheetName)
        if (!cells) return null
        return (row, column) => {
          const cell = cells[row]?.[column]
          return isObject(cell) ? cell : null
        }
      },
      extent: (sheetName) => {
        const cells = cellsOf(sheetName)
        if (!cells) return null
        let lastRow = 0
        let lastColumn = 0
        for (const [r, columns] of Object.entries(cells)) {
          if (!isObject(columns)) continue
          for (const [c, cell] of Object.entries(columns)) {
            if (!isObject(cell) || (cell.v === undefined && !cell.f)) continue
            lastRow = Math.max(lastRow, Number(r) || 0)
            lastColumn = Math.max(lastColumn, Number(c) || 0)
          }
        }
        return { lastRow, lastColumn }
      },
    }
  }

  view(unitId: string): BudgetView {
    return {
      budget: this.budget(unitId),
      sections: new Map(this.sections(unitId).map((s) => [s.id, s])),
      issued: this.issued(unitId),
      current: (sheetId, row, column) => this.workbook(unitId).getSheetBySheetId(sheetId)?.getCellRaw(row, column) ?? null,
    }
  }

  /** Checks a decoded returned file against this budget (nothing changes). */
  async check(unitId: string, name: string, data: Partial<IWorkbookData>): Promise<SubmissionCheck> {
    return checkSubmission(BudgetService.returnedFile(name, data), this.view(unitId))
  }

  /**
   * Merges a checked submission: the input values into the budget's cells, the sections marked
   * Submitted with the submission added to their history (newest replaces the cells; the last
   * ten are kept). ONE undo step.
   */
  async applySubmission(unitId: string, check: SubmissionCheck, fileName: string): Promise<{ changed: number }> {
    if (!check.ok || !check.template || !check.manifest) throw new Error(check.refused ?? 'This file was not accepted.')
    // Checked again: the budget may have changed since the preview.
    for (const id of check.template.sectionIds) {
      const section = this.section(unitId, id)
      if (!section) throw new Error('A section of this submission is no longer in the budget.')
      if (section.status === 'locked') throw new Error(`“${section.name}” is locked; unlock it before importing a new submission.`)
    }
    const at = this.now()
    const template = check.template
    await oneStep(this.injector, unitId, `Import budget submission from ${template.owner}`, (step) => {
      const bySheet = new Map<string, CellGrid>()
      for (const change of check.changes) {
        const section = this.section(unitId, change.sectionId)!
        const grid = bySheet.get(section.sheetId) ?? {}
        ;(grid[change.row] ??= {})[change.column] = { v: change.new === null ? '' : change.new, t: change.new === null ? 1 : 2 } as ICellData
        bySheet.set(section.sheetId, grid)
      }
      for (const [sheetId, grid] of bySheet) step.setCells(sheetId, this.clearBlanks(unitId, sheetId, grid))
      for (const layout of template.sections) {
        const section = this.section(unitId, layout.id)!
        const record = {
          at,
          token: template.token,
          file: cleanText(fileName, 120),
          changed: check.changes.filter((c) => c.sectionId === layout.id).length,
          lockedEdits: check.lockedEdits.length,
          values: check.values[layout.id] ?? [],
        }
        this.store.set(unitId, `section:${layout.id}`, {
          ...section,
          status: 'submitted',
          lastSubmittedAt: at,
          history: [...section.history, record].slice(-LIMITS.history),
          approved: undefined,
          comment: check.lockedEdits.length ? `Submission changed ${check.lockedEdits.length} locked cell${check.lockedEdits.length === 1 ? '' : 's'} (ignored).` : section.comment,
        })
      }
      this.writeStatus(step)
    })
    return { changed: check.changes.length }
  }

  /** A blank submission empties the cell but keeps its style. */
  private clearBlanks(unitId: string, sheetId: string, grid: CellGrid): CellGrid {
    const sheet = this.sheet(unitId, sheetId)
    for (const [r, columns] of Object.entries(grid)) {
      for (const [c, cell] of Object.entries(columns)) {
        if (cell && cell.v === '') {
          const existing = sheet.getCellRaw(Number(r), Number(c))
          columns[Number(c)] = existing?.s ? { s: existing.s } : null
        }
      }
    }
    return grid
  }

  // ------------------------------------------------------------------ approve, reject, lock

  async approve(unitId: string, id: string, note?: string): Promise<Section> {
    const section = this.require(unitId, id)
    if (!canApprove(section)) throw new Error(`“${section.name}” can be approved once it has been submitted.`)
    const by = this.who()
    const next: Section = { ...section, status: 'approved', approved: { by, at: this.now() }, comment: cleanText(note, 500) || undefined }
    await this.change(unitId, next, `Approve budget section ${section.name}`)
    this.logAudit(unitId, section, next, `Budget section “${section.name}” (${section.owner}) approved by ${by.name}${next.comment ? `: ${next.comment}` : ''}`)
    return next
  }

  async reject(unitId: string, id: string, comment: string): Promise<Section> {
    const section = this.require(unitId, id)
    if (!canReject(section)) throw new Error(`“${section.name}” can be rejected once it has been submitted.`)
    const text = cleanText(comment, 500)
    if (!text) throw new Error('Say why the section is rejected (the comment goes to its owner).')
    const by = this.who()
    const next: Section = { ...section, status: 'rejected', approved: undefined, comment: `Rejected by ${by.name}: ${text}` }
    await this.change(unitId, next, `Reject budget section ${section.name}`)
    this.logAudit(unitId, section, next, `Budget section “${section.name}” (${section.owner}) rejected by ${by.name}: ${text}`)
    return next
  }

  /** Makes an approved section read-only (sheet protection) and records who and when: one undo step. */
  async lock(unitId: string, id: string): Promise<Section> {
    const section = this.require(unitId, id)
    if (!canLock(section)) throw new Error(`“${section.name}” can be locked once it is approved.`)
    const by = this.who()
    const next: Section = { ...section, status: 'locked', locked: { by, at: this.now() } }
    await this.change(unitId, next, `Lock budget section ${section.name}`, true)
    this.logAudit(unitId, section, next, `Budget section “${section.name}” (${section.owner}) locked by ${by.name}`)
    return next
  }

  async unlock(unitId: string, id: string): Promise<Section> {
    const section = this.require(unitId, id)
    if (!canUnlock(section)) throw new Error(`“${section.name}” is not locked.`)
    const next: Section = { ...section, status: 'approved', locked: undefined }
    await this.change(unitId, next, `Unlock budget section ${section.name}`, true)
    this.logAudit(unitId, section, next, `Budget section “${section.name}” (${section.owner}) unlocked by ${this.who().name}`)
    return next
  }

  private require(unitId: string, id: string): Section {
    const section = this.section(unitId, id)
    if (!section) throw new Error('That section no longer exists.')
    return section
  }

  private async change(unitId: string, next: Section, label: string, protect = false): Promise<void> {
    const clean = JSON.parse(JSON.stringify(next)) as Section
    await oneStep(this.injector, unitId, label, (step) => {
      this.store.set(unitId, `section:${next.id}`, clean)
      if (protect) this.applyProtection(step, next.sheetId)
      this.writeStatus(step)
    })
  }

  /** Sheet protection over a sheet's locked sections: they are locked cells, everything else unlocked. */
  private applyProtection(step: OneStep, sheetId: string): void {
    const unitId = step.unitId
    const commands = this.injector.get(ICommandService)
    if (!commands.hasCommand(SET_PROTECTION_MUTATION)) return
    const before = readProtection(readResource(this.injector, unitId, PROTECTION_RESOURCE))
    const budget = this.budget(unitId)!
    const locked = this.sections(unitId).filter((s) => s.sheetId === sheetId && s.status === 'locked').map((s) => s.area)
    const managed = { ...(budget.managed ?? {}) }
    const current = before.sheets[sheetId] ?? emptySheet()
    if (!managed[sheetId]) {
      if (!locked.length) return
      managed[sheetId] = { baseUnlocked: current.attrs ? [...current.unlocked] : null }
    }
    const base = managed[sheetId].baseUnlocked
    let sheet = current
    if (!locked.length) {
      sheet = base === null ? { ...current, attrs: null, unlocked: [] } : { ...current, unlocked: base }
      delete managed[sheetId]
    } else {
      const outer = base === null ? [WHOLE_SHEET] : base.map(parseAreaA1).filter((a): a is Area => !!a)
      const attrs = base === null ? protectionAttrs({ formatCells: true, formatColumns: true, formatRows: true }) : current.attrs
      sheet = { ...current, attrs, unlocked: subtractAreas(outer, locked).map(areaA1) }
    }
    const next: ProtectionState = { ...before, sheets: { ...before.sheets, [sheetId]: sheet } }
    step.push([{ id: SET_PROTECTION_MUTATION, params: { unitId, value: next } }], [{ id: SET_PROTECTION_MUTATION, params: { unitId, value: before } }])
    this.store.set(unitId, 'budget', { ...budget, managed })
  }

  /** When the sign-off audit trail is tracking this workbook, the decision goes into its log (src/audit-trail's mutation). */
  private logAudit(unitId: string, before: Section, after: Section, reason: string): void {
    const commands = this.injector.get(ICommandService)
    if (!commands.hasCommand(AUDIT_MUTATION)) return
    const state = readAuditState(readResource(this.injector, unitId, AUDIT_TRAIL_RESOURCE))
    if (!isTracking(state)) return
    const budget = this.budget(unitId)
    const statusSheet = budget?.statusSheetId ? this.workbook(unitId).getSheetBySheetId(budget.statusSheetId) : null
    const index = this.sections(unitId).findIndex((s) => s.id === after.id)
    const row = STATUS_FIRST_ROW + Math.max(0, index)
    const by = this.who()
    const id = `budget-${this.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`
    commands.syncExecuteCommand(AUDIT_MUTATION, {
      unitId,
      key: `edit:${id}`,
      value: {
        id,
        at: this.now(),
        sheetId: statusSheet?.getSheetId() ?? after.sheetId,
        sheetName: statusSheet?.getName() ?? STATUS_SHEET,
        who: by,
        cells: [{ row, col: STATUS_COLUMNS.status, a1: a1(row, STATUS_COLUMNS.status), old: STATUS_TEXT[before.status], new: STATUS_TEXT[after.status] }],
        reason: reason.slice(0, 1000),
        kinds: ['budget'],
      },
    })
  }

  // ------------------------------------------------------------------ the status sheet

  /** Rewrites the "Budget Status" sheet (creating it the first time) inside `step`. */
  writeStatus(step: OneStep): void {
    const unitId = step.unitId
    const budget = this.budget(unitId)
    if (!budget) return
    const workbook = step.workbook
    let sheet = budget.statusSheetId ? workbook.getSheetBySheetId(budget.statusSheetId) : null
    if (!sheet) {
      const id = `budget-status-${Math.random().toString(36).slice(2, 10)}`
      step.insertSheet({
        id,
        name: freeSheetName(workbook, STATUS_SHEET),
        rowCount: 260,
        columnCount: 12,
        columnData: { 0: { w: 200 }, 1: { w: 130 }, 2: { w: 96 }, 3: { w: 96 }, 4: { w: 130 }, 5: { w: 90 }, 6: { w: 200 }, 7: { w: 280 }, 8: { w: 120 } },
      })
      this.store.set(unitId, 'budget', { ...budget, statusSheetId: id })
      sheet = workbook.getSheetBySheetId(id)!
    }
    const sections = this.sections(unitId)
    const cells: CellGrid = {}
    const put = (row: number, column: number, cell: ICellData | null) => {
      ;(cells[row] ??= {})[column] = cell
    }
    const text = (row: number, column: number, v: string, s?: IStyleData) => put(row, column, { v, t: 1, ...(s ? { s } : {}) })
    const p = progress(sections)
    text(0, 0, `Budget status: ${budget.name}`, cellStyle('title'))
    text(1, 0, 'Progress', cellStyle('label', undefined, true))
    text(1, 1, p.text, cellStyle('label', undefined, true))
    text(2, 0, 'Returned files are matched to their template by a token: a consistency check, not a security boundary.', cellStyle('note'))
    STATUS_HEADERS.forEach((h, c) => text(STATUS_FIRST_ROW - 1, c, h, cellStyle('header')))
    const money = '#,##0_);(#,##0)'
    sections.forEach((s, i) => {
      const row = STATUS_FIRST_ROW + i
      const budgetSheet = workbook.getSheetBySheetId(s.sheetId)
      text(row, 0, s.name)
      text(row, 1, s.owner)
      text(row, 2, s.due ?? '')
      text(row, 3, STATUS_TEXT[s.status], cellStyle('label', undefined, true))
      text(row, 4, s.lastSubmittedAt ? stamp(s.lastSubmittedAt) : '')
      text(row, 5, String(s.history.length))
      const signed = s.locked ? `Locked by ${s.locked.by.name}, ${stamp(s.locked.at)}` : s.approved ? `Approved by ${s.approved.by.name}, ${stamp(s.approved.at)}` : ''
      text(row, 6, signed)
      text(row, 7, s.comment ?? '')
      if (budgetSheet) put(row, 8, { f: `=${this.totalFormula(budgetSheet, s)}`, s: cellStyle('formula', money) })
      else text(row, 8, '#REF!')
    })
    const totalRow = STATUS_FIRST_ROW + sections.length
    text(totalRow, 0, 'Total', cellStyle('label', undefined, true))
    put(totalRow, 8, sections.length ? { f: `=SUM(I${STATUS_FIRST_ROW + 1}:I${totalRow})`, s: { ...cellStyle('formula', money, true), bd: { t: { s: 1, cl: { rgb: '#000000' } } } } } : { v: 0, t: 2, s: cellStyle('formula', money, true) })
    // Clear rows left from a longer list.
    const last = Math.max(sheet.getLastRowWithContent(), totalRow)
    for (let row = totalRow + 1; row <= last; row++) for (let c = 0; c < STATUS_HEADERS.length; c++) put(row, c, null)
    for (let c = 1; c < STATUS_HEADERS.length; c++) if (c !== 8) put(totalRow, c, null)
    step.setCells(sheet.getSheetId(), cells)
  }

  /** `SUM(Sheet!C10:N14)` over a section's rows that are not formulas (subtotals are not counted twice). */
  private totalFormula(sheet: Worksheet, section: Section): string {
    const name = quoteSheet(sheet.getName())
    const a = section.area
    const runs: Area[] = []
    for (let row = a.startRow; row <= a.endRow; row++) {
      const formulaRow = (() => {
        for (let c = a.startColumn; c <= a.endColumn; c++) {
          const cell = sheet.getCellRaw(row, c)
          if (cell?.f || cell?.si) return true
        }
        return false
      })()
      if (formulaRow) continue
      const last = runs[runs.length - 1]
      if (last && last.endRow === row - 1) last.endRow = row
      else runs.push({ startRow: row, endRow: row, startColumn: a.startColumn, endColumn: a.endColumn })
    }
    if (!runs.length) return '0'
    return `SUM(${runs.map((r) => `${name}!${areaA1(r)}`).join(',')})`
  }
}

export const STATUS_HEADERS = ['Section', 'Owner', 'Due', 'Status', 'Last submission', 'Submissions', 'Approved / locked', 'Comment', 'Total']
export const STATUS_FIRST_ROW = 5
export const STATUS_COLUMNS = { status: 3, total: 8 } as const

const TEMPLATE_STYLES = {
  input: (format?: string) => cellStyle('input', format),
  label: (bold = false) => cellStyle('label', undefined, bold),
  title: cellStyle('title'),
  note: cellStyle('note'),
  reference: (format?: string) => ({ ...cellStyle('note', format), it: 1 as const }),
  calculated: (format?: string) => ({ ...cellStyle('formula', format), it: 1 as const }),
  total: (format?: string) => ({ ...cellStyle('formula', format, true), bd: { t: { s: 1, cl: { rgb: '#000000' } } } }),
}
