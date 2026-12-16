/**
 * The audit trail in a form that does not depend on sheet ids (an .xlsx keeps sheet names, not
 * ids): every sheet id is replaced by the sheet's name on export and looked up again on import.
 * Entries on sheets that no longer exist keep the name they were logged with. Pure.
 */
import { type AuditState, readAuditState } from './model'

const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)

export function toPortable(state: AuditState, nameOf: (sheetId: string) => string | undefined): unknown {
  const name = (id: string) => nameOf(id) ?? ''
  const edits = Object.fromEntries(Object.entries(state.edits).map(([id, e]) => [id, { ...e, sheetId: undefined, sheet: name(e.sheetId) || e.sheetName }]))
  const counts = Object.fromEntries(Object.entries(state.counts).map(([key, c]) => [key, { ...c, sheets: Object.fromEntries(Object.entries(c.sheets).map(([id, s]) => [name(id) || s.name, s])) }]))
  const settings = {
    ...state.settings,
    marked: state.settings.marked.map(({ sheetId, ...rest }) => ({ ...rest, sheet: name(sheetId) })).filter((m) => m.sheet),
    reportSheets: state.settings.reportSheets.map(name).filter(Boolean),
  }
  const archive = state.archive ? { ...state.archive, byCell: state.archive.byCell.map(({ sheetId, ...rest }) => ({ ...rest, sheet: name(sheetId) || rest.sheetName })) } : null
  return { version: 1, settings, signoffs: state.signoffs, edits, counts, archive }
}

export function fromPortable(raw: unknown, idOf: (sheetName: string) => string | undefined): AuditState {
  if (!isObject(raw)) return readAuditState(null)
  const id = (sheet: unknown) => (typeof sheet === 'string' ? idOf(sheet) : undefined)
  const edits = isObject(raw.edits)
    ? Object.fromEntries(Object.entries(raw.edits).map(([key, e]) => [key, isObject(e) ? { ...e, sheetId: id(e.sheet) ?? `missing:${String(e.sheet ?? '')}`.slice(0, 100) } : e]))
    : {}
  const counts = isObject(raw.counts)
    ? Object.fromEntries(Object.entries(raw.counts).map(([key, c]) => [key, isObject(c) && isObject(c.sheets) ? { ...c, sheets: Object.fromEntries(Object.entries(c.sheets).map(([sheet, s]) => [id(sheet) ?? `missing:${sheet}`.slice(0, 100), s])) } : c]))
    : {}
  const settings = isObject(raw.settings)
    ? {
        ...raw.settings,
        marked: (Array.isArray(raw.settings.marked) ? raw.settings.marked : []).map((m) => (isObject(m) ? { ...m, sheetId: id(m.sheet) } : m)),
        reportSheets: (Array.isArray(raw.settings.reportSheets) ? raw.settings.reportSheets : []).map(id).filter(Boolean),
      }
    : undefined
  const archive = isObject(raw.archive)
    ? { ...raw.archive, byCell: (Array.isArray(raw.archive.byCell) ? raw.archive.byCell : []).map((c) => (isObject(c) ? { ...c, sheetId: id(c.sheet) ?? `missing:${String(c.sheet ?? '')}`.slice(0, 100) } : c)) }
    : null
  return readAuditState({ settings, signoffs: raw.signoffs, edits, counts, archive })
}
