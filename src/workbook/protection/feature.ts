/**
 * Protection on the UI thread: the SHEET_EXCEL_PROTECTION_PLUGIN resource,
 * enforcing it (commands a protected sheet or workbook refuses are cancelled
 * before they run), and protecting/unprotecting with passwords.
 *
 * A workbook opened from .xlsx starts from the protection the importer kept
 * (hashes only, in the extras resource); from then on this resource is what
 * the xlsx exporter writes (src/io/xlsx/protection.ts).
 */
import type { IDisposable, Injector } from '@univerjs/presets'
import { CanceledError, ICommandService } from '@univerjs/presets'
import { EXTRAS_RESOURCE } from '../../io/xlsx/extras'
import { readResource } from '../resources'
import { ResourceStore } from '../store'
import { hashAttributes, hashOf, hashPassword, verifyPassword, withoutHash } from './hash'
import { type AllowEditRange, allows, cellAccess, emptySheet, fromImported, isProtectionEmpty, type ProtectionState, protectionAttrs, readProtection, type SheetAction, type SheetProtection } from './model'
import { requirementOf } from './rules'

/** Stored in files: never rename. */
export const PROTECTION_RESOURCE = 'SHEET_EXCEL_PROTECTION_PLUGIN'
export const SET_PROTECTION_MUTATION = 'workbook.mutation.set-protection'

interface Box {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

export interface ProtectionHost {
  activeUnitId(): string | null
  activeSheetId(): string | null
  selection(): Box[]
  notify(text: string, kind?: 'warning' | 'error' | 'info' | 'success'): void
  /** Asks for an allow-edit range's password; resolves once unlocked or cancelled. */
  askRangePassword(range: AllowEditRange, sheetId: string): void
}

/** Most cells checked one by one; larger targets are refused unless the whole sheet is editable. */
const MAX_CHECKED_CELLS = 100_000

export class ProtectionFeature {
  readonly store: ResourceStore<ProtectionState>
  private readonly seeded = new Set<string>()
  /** Password-protected allow-edit ranges unlocked in this session, by unit|sheet|name. */
  private readonly unlockedRanges = new Set<string>()
  private readonly disposables: IDisposable[] = []
  /** Set while this feature runs commands of its own. */
  private bypass = false

  constructor(private readonly injector: Injector, private readonly host: ProtectionHost) {
    this.store = new ResourceStore<ProtectionState>(injector, {
      name: PROTECTION_RESOURCE,
      mutationId: SET_PROTECTION_MUTATION,
      empty: () => ({ version: 1, sheets: {}, workbook: null }),
      read: readProtection,
      isEmpty: isProtectionEmpty,
    })
    this.disposables.push(injector.get(ICommandService).beforeCommandExecuted((info) => this.check(info.id, info.params as Record<string, unknown> | undefined)))
  }

  /** The workbook's protection (seeded once from an imported file's). */
  state(unitId: string): ProtectionState {
    const current = this.store.get(unitId)
    if (!this.seeded.has(unitId)) {
      this.seeded.add(unitId)
      if (isProtectionEmpty(current)) {
        const imported = fromImported(readResource(this.injector, unitId, EXTRAS_RESOURCE))
        if (!isProtectionEmpty(imported)) {
          this.store.seed(unitId, imported)
          return imported
        }
      }
    }
    return current
  }

  sheet(unitId: string, sheetId: string): SheetProtection {
    return this.state(unitId).sheets[sheetId] ?? emptySheet()
  }

  isSheetProtected(unitId: string, sheetId: string): boolean {
    return !!this.sheet(unitId, sheetId).attrs
  }

  isWorkbookProtected(unitId: string): boolean {
    const attrs = this.state(unitId).workbook
    return !!attrs && (attrs.lockStructure === '1' || attrs.lockStructure === 'true')
  }

  private setSheet(unitId: string, sheetId: string, change: (sheet: SheetProtection) => SheetProtection): boolean {
    const state = this.state(unitId)
    return this.store.set(unitId, { ...state, sheets: { ...state.sheets, [sheetId]: change(state.sheets[sheetId] ?? emptySheet()) } })
  }

  // ------------------------------------------------------------- actions

  /** Protect Sheet. The password (optional) is hashed; it is never stored. */
  async protectSheet(unitId: string, sheetId: string, allowed: Partial<Record<SheetAction, boolean>>, password?: string): Promise<boolean> {
    const attrs = protectionAttrs(allowed)
    if (password) Object.assign(attrs, hashAttributes(await hashPassword(password)))
    return this.setSheet(unitId, sheetId, (sheet) => ({ ...sheet, attrs }))
  }

  sheetNeedsPassword(unitId: string, sheetId: string): boolean {
    return !!hashOf(this.sheet(unitId, sheetId).attrs)
  }

  /** Unprotect Sheet. Resolves to an error message, or null when done. */
  async unprotectSheet(unitId: string, sheetId: string, password = ''): Promise<string | null> {
    const attrs = this.sheet(unitId, sheetId).attrs
    if (!attrs) return null
    const stored = hashOf(attrs)
    if (stored) {
      try {
        if (!(await verifyPassword(stored, password))) return 'The password you supplied is not correct.'
      } catch (error) {
        return error instanceof Error ? error.message : String(error)
      }
    }
    this.setSheet(unitId, sheetId, (sheet) => ({ ...sheet, attrs: null }))
    return null
  }

  async protectWorkbook(unitId: string, password?: string): Promise<boolean> {
    const attrs: Record<string, string> = { lockStructure: '1' }
    if (password) Object.assign(attrs, hashAttributes(await hashPassword(password), 'workbook'))
    return this.store.set(unitId, { ...this.state(unitId), workbook: attrs })
  }

  workbookNeedsPassword(unitId: string): boolean {
    return !!hashOf(this.state(unitId).workbook, 'workbook')
  }

  async unprotectWorkbook(unitId: string, password = ''): Promise<string | null> {
    const attrs = this.state(unitId).workbook
    if (!attrs) return null
    const stored = hashOf(attrs, 'workbook')
    if (stored) {
      try {
        if (!(await verifyPassword(stored, password))) return 'The password you supplied is not correct.'
      } catch (error) {
        return error instanceof Error ? error.message : String(error)
      }
    }
    // Keep revision/window flags Excel may have set; only structure protection is lifted.
    const rest = withoutHash(attrs, 'workbook')
    delete rest.lockStructure
    const left = Object.entries(rest).some(([key, value]) => key.startsWith('lock') && (value === '1' || value === 'true'))
    this.store.set(unitId, { ...this.state(unitId), workbook: left ? rest : null })
    return null
  }

  /** Format Cells > Protection > Locked, for ranges of a sheet. */
  setLocked(unitId: string, sheetId: string, ranges: Box[], lock: boolean, apply: (unlocked: string[], ranges: Box[], lock: boolean) => string[]): boolean {
    return this.setSheet(unitId, sheetId, (sheet) => ({ ...sheet, unlocked: apply(sheet.unlocked, ranges, lock) }))
  }

  async setAllowEditRanges(unitId: string, sheetId: string, ranges: Array<AllowEditRange & { password?: string }>): Promise<boolean> {
    const out: AllowEditRange[] = []
    for (const range of ranges) {
      const { password, ...rest } = range
      out.push(password ? { ...rest, hash: hashAttributes(await hashPassword(password)) } : rest)
    }
    return this.setSheet(unitId, sheetId, (sheet) => ({ ...sheet, ranges: out }))
  }

  /** Unlocks a password-protected allow-edit range for this session. */
  async unlockRange(unitId: string, sheetId: string, range: AllowEditRange, password: string): Promise<string | null> {
    const stored = hashOf(range.hash)
    if (stored && !(await verifyPassword(stored, password))) return 'The password you supplied is not correct.'
    this.unlockedRanges.add(`${unitId}|${sheetId}|${range.name}`)
    return null
  }

  /** Runs `action` without protection checks (for this feature's own changes). */
  unchecked<T>(action: () => T): T {
    this.bypass = true
    try {
      return action()
    } finally {
      this.bypass = false
    }
  }

  // ------------------------------------------------------------- enforcement

  private unlockedNames(unitId: string, sheetId: string): Set<string> {
    const prefix = `${unitId}|${sheetId}|`
    return new Set([...this.unlockedRanges].filter((key) => key.startsWith(prefix)).map((key) => key.slice(prefix.length)))
  }

  /** Throws CanceledError (which Univer treats as a quiet "not done") when protection refuses the command. */
  private check(id: string, params: Record<string, unknown> | undefined): void {
    if (this.bypass) return
    const requirement = requirementOf(id)
    if (!requirement) return
    // Closing the cell editor (visible: false) is always allowed.
    if (id.startsWith('sheet.operation.set-cell-edit-visible') && params?.visible !== true) return
    const unitId = typeof params?.unitId === 'string' ? params.unitId : this.host.activeUnitId()
    if (!unitId) return
    if (requirement.kind === 'structure') {
      if (this.isWorkbookProtected(unitId)) this.refuse('The workbook structure is protected. Use Review > Protect Workbook to unprotect it.')
      return
    }
    const sheetId = typeof params?.subUnitId === 'string' ? params.subUnitId : this.host.activeSheetId()
    if (!sheetId) return
    const sheet = this.sheet(unitId, sheetId)
    if (!sheet.attrs) return
    if (requirement.kind === 'action') {
      if (!allows(sheet.attrs, requirement.action)) this.refuse('The sheet is protected, so this is not allowed. Use Review > Unprotect Sheet to change it.')
      return
    }
    if (requirement.kind === 'format' && allows(sheet.attrs, 'formatCells')) return
    const targets = targetRanges(params) ?? this.host.selection()
    const names = this.unlockedNames(unitId, sheetId)
    let checked = 0
    for (const box of targets) {
      for (let row = box.startRow; row <= box.endRow; row++) {
        for (let column = box.startColumn; column <= box.endColumn; column++) {
          if (++checked > MAX_CHECKED_CELLS) this.refuse('The sheet is protected and the selection is too large to check. Select fewer cells.')
          const access = cellAccess(sheet, row, column, names)
          if (access.editable) continue
          if (access.range) {
            this.host.askRangePassword(access.range, sheetId)
            throw new CanceledError()
          }
          this.refuse('The cell or chart you are trying to change is on a protected sheet. To make a change, unprotect the sheet (Review > Unprotect Sheet).')
        }
      }
    }
  }

  private lastNotice = 0
  private refuse(message: string): never {
    // One message per gesture: a drag can fire several refused commands.
    if (Date.now() - this.lastNotice > 800) this.host.notify(message, 'warning')
    this.lastNotice = Date.now()
    throw new CanceledError()
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.store.dispose()
  }
}

/** Ranges a command names in its params (`range`, `ranges`, `selections`), clipped to sane sizes. */
function targetRanges(params: Record<string, unknown> | undefined): Box[] | null {
  if (!params) return null
  const out: Box[] = []
  const add = (value: unknown) => {
    const r = value as Partial<Box> | null
    if (r && typeof r.startRow === 'number' && typeof r.startColumn === 'number') {
      out.push({ startRow: r.startRow, endRow: typeof r.endRow === 'number' ? r.endRow : r.startRow, startColumn: r.startColumn, endColumn: typeof r.endColumn === 'number' ? r.endColumn : r.startColumn })
    }
  }
  add(params.range)
  if (Array.isArray(params.ranges)) params.ranges.forEach(add)
  if (params.cellValue && typeof params.cellValue === 'object' && !out.length) {
    for (const [row, columns] of Object.entries(params.cellValue as Record<string, Record<string, unknown>>)) {
      for (const column of Object.keys(columns ?? {})) add({ startRow: Number(row), startColumn: Number(column) })
    }
  }
  return out.length ? out : null
}

