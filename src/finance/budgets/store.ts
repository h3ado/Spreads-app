/**
 * The `SHEET_FIN_BUDGETS_PLUGIN` store (eager: the resource must exist before a workbook loads),
 * and sections that follow inserted, deleted and moved rows and columns. Everything else about
 * budgets loads on first use.
 */
import type { IDisposable, IMutationInfo, Injector } from '@univerjs/presets'
import { followReferences } from '../../refs/follow'
import { moveArea, moveCell } from '../../refs/mover'
import { KeyedResourceStore, type SetItemParams } from '../../util/keyed-resource'
import { BUDGETS_RESOURCE, type IssuedTemplate, LIMITS, readItem, type Section, SET_BUDGETS_MUTATION } from './model'

export function createBudgetStore(injector: Injector): KeyedResourceStore<unknown> {
  return new KeyedResourceStore<unknown>(injector, {
    resource: BUDGETS_RESOURCE,
    mutation: SET_BUDGETS_MUTATION,
    read: (raw, key) => readItem(raw, key),
    definition: (item) => JSON.stringify(item),
    max: LIMITS.sections + LIMITS.templates + 4,
  })
}

/**
 * Sections (their cells and reference rows) and issued templates (the budget cells their inputs
 * go to) follow structure changes in the same undo step. A section whose cells are all deleted
 * goes with them (undo brings it back).
 */
export function followBudgetSections(injector: Injector, store: KeyedResourceStore<unknown>): IDisposable {
  return followReferences(injector, (event) => {
    const redos: Array<IMutationInfo<SetItemParams<unknown>>> = []
    const undos: Array<IMutationInfo<SetItemParams<unknown>>> = []
    const items = store.list(event.unitId)
    const sheetOf = new Map<string, string>()
    for (const [key, value] of items) {
      if (!key.startsWith('section:')) continue
      const section = value as Section
      sheetOf.set(section.id, section.sheetId)
      let area: Section['area'] | null = { ...section.area }
      let rows = [...(section.referenceRows ?? [])]
      for (const change of event.changes) {
        if (!area) break
        if (change.kind === 'remove-sheet' && change.sheetId === section.sheetId) {
          area = null
          break
        }
        const moved = moveArea(area, section.sheetId, change)
        if (moved !== undefined) area = moved
        rows = rows.flatMap((row) => {
          const cell = moveCell({ row, column: area?.startColumn ?? 0 }, section.sheetId, change)
          return cell === null ? [] : [cell === undefined ? row : cell.row]
        })
      }
      if (area && JSON.stringify(area) === JSON.stringify(section.area) && rows.join() === (section.referenceRows ?? []).join()) continue
      const next = area ? { ...section, area, ...(rows.length ? { referenceRows: rows } : { referenceRows: undefined }) } : null
      redos.push({ id: SET_BUDGETS_MUTATION, params: { unitId: event.unitId, id: key, value: next && JSON.parse(JSON.stringify(next)) } })
      undos.push({ id: SET_BUDGETS_MUTATION, params: { unitId: event.unitId, id: key, value: section } })
    }
    for (const [key, value] of items) {
      if (!key.startsWith('template:')) continue
      const template = value as IssuedTemplate
      let changed = false
      const sections = template.sections.map((layout) => {
        const sheetId = sheetOf.get(layout.id)
        if (!sheetId) return layout
        let columns = [...layout.columns]
        const rows = layout.rows.map((r) => ({ ...r }))
        for (const change of event.changes) {
          for (const r of rows) {
            const cell = moveCell({ row: r.budgetRow, column: columns[0] ?? 0 }, sheetId, change)
            if (cell) r.budgetRow = cell.row
          }
          columns = columns.map((c) => {
            const cell = moveCell({ row: rows[0]?.budgetRow ?? 0, column: c }, sheetId, change)
            return cell ? cell.column : c
          })
        }
        if (columns.join() !== layout.columns.join() || rows.some((r, i) => r.budgetRow !== layout.rows[i].budgetRow)) changed = true
        return { ...layout, columns, rows }
      })
      if (!changed) continue
      redos.push({ id: SET_BUDGETS_MUTATION, params: { unitId: event.unitId, id: key, value: { ...template, sections } } })
      undos.push({ id: SET_BUDGETS_MUTATION, params: { unitId: event.unitId, id: key, value: template } })
    }
    return redos.length ? { redos, undos } : null
  })
}
