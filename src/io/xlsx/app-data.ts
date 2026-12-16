import { ALERTS_RESOURCE, type AlertRule, readRule } from '../../alerts/model'
import { AUDIT_TRAIL_RESOURCE, isEmptyAuditState, readAuditState } from '../../audit-trail/model'
import { fromPortable, toPortable } from '../../audit-trail/portable'
import { BRANCHES_RESOURCE, isEmptyBranches, readBranches } from '../../branches/model'
import { DATA_RESOURCE } from '../../data/db/persist'
import { readTimeline, type Timeline, TIMELINE_RESOURCE } from '../../finance/timeline/model'
import { exportPlanningParts, importPlanningParts } from '../../finance/budgets/planning-parts'
import { PLUGINS_RESOURCE, readPlugins } from '../../plugins/state'
import { parseKey, readSchedule, type Schedule, SCHEDULES_RESOURCE } from '../../schedule/model'
import { readAppPart, writeAppPart } from './app-parts'
import type { ExportContext, ImportContext } from './context'

/**
 * App-only workbook data that Excel has no place for, each in its own custom XML part
 * (app-parts.ts), so a round trip through .xlsx in this app keeps it and Excel ignores it:
 *
 * - `urn:spreadsheet-app:plugins` — workbook plugins (`SHEET_PLUGINS_PLUGIN`): manifests and
 *   their on/off switch. Re-validated on import; whether a plugin may run is still asked per
 *   session ("Enable plugins"), never taken from the file.
 * - `urn:spreadsheet-app:schedules` — scheduled refresh (`SHEET_SCHEDULES_PLUGIN`). Connection
 *   and query keys keep their ids (their own parts keep them); a pivot schedule names the
 *   pivot by its top-left cell (sheet name, row, column), since pivots get new ids on import.
 * - `urn:spreadsheet-app:alerts` — alert rules (`SHEET_ALERTS_PLUGIN`); cell targets name their
 *   sheet by name (sheet ids are not kept by .xlsx).
 * - `urn:spreadsheet-app:timelines` — timelines (`SHEET_TIMELINE_PLUGIN`, src/finance/timeline),
 *   naming their sheet by name. The header block itself is plain cells and the `TL_…` names are
 *   ordinary defined names, so Excel shows and calculates with both; PERIOD.* formulas show
 *   their last values there.
 * - `urn:spreadsheet-app:branches` — branch metadata (`SHEET_BRANCHES_PLUGIN`). The snapshots
 *   the branches point at stay in Version History on this computer and in .sheet files only
 *   (size); the report says so.
 * - `urn:spreadsheet-app:audit-trail` — the sign-off chain (hashes + metadata) and the input
 *   change log (`SHEET_AUDIT_TRAIL_PLUGIN`, src/audit-trail), naming sheets by name. The signed
 *   versions themselves stay in Version History on this computer.
 */

const PART = { plugins: 'plugins', schedules: 'schedules', alerts: 'alerts', branches: 'branches', timelines: 'timelines', auditTrail: 'audit-trail' } as const

interface Keyed<T> { version: 1; items: Record<string, T> }
const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)
const itemsOf = (value: unknown): Record<string, unknown> => (isObject(value) && isObject(value.items) ? value.items : {})
const plural = (n: number, word: string) => `${n} ${word}${n === 1 ? '' : word.endsWith('ch') ? 'es' : 's'}`

interface PivotRef { id: string; anchor?: { sheetId?: string; row?: number; column?: number } }
const pivotsOf = (resources: Record<string, unknown>): PivotRef[] => {
  const data = resources[DATA_RESOURCE] as { pivots?: PivotRef[] } | undefined
  return Array.isArray(data?.pivots) ? data.pivots : []
}

// ------------------------------------------------------------------ export

export async function exportAppData(ctx: ExportContext): Promise<void> {
  const nameOf = (sheetId: string) => ctx.sheets.find((sheet) => sheet.id === sheetId)?.name

  const plugins = readPlugins(ctx.resources[PLUGINS_RESOURCE])
  if (plugins.plugins.length) {
    await writeAppPart(ctx, PART.plugins, plugins)
    ctx.report.info('Plugins', `${plural(plugins.plugins.length, 'workbook plugin')} saved in the file for this app; Excel keeps them but does not run them. When the file is opened here they wait for "Enable plugins".`)
  }

  const schedules: Record<string, Schedule & { pivot?: { sheet: string; row: number; column: number } }> = {}
  let lostSchedules = 0
  for (const [key, raw] of Object.entries(itemsOf(ctx.resources[SCHEDULES_RESOURCE]))) {
    const parsed = parseKey(key)
    const schedule = readSchedule(raw)
    if (!parsed || !schedule) continue
    if (parsed.kind !== 'pivot') {
      schedules[key] = schedule
      continue
    }
    // Pivots are re-created with new ids on import: name the pivot by where it is.
    const pivot = pivotsOf(ctx.resources).find((p) => p.id === parsed.id)
    const sheet = pivot?.anchor?.sheetId ? nameOf(pivot.anchor.sheetId) : undefined
    if (!pivot || sheet === undefined || !Number.isInteger(pivot.anchor?.row) || !Number.isInteger(pivot.anchor?.column)) {
      lostSchedules++
      continue
    }
    schedules[key] = { ...schedule, pivot: { sheet, row: pivot.anchor!.row!, column: pivot.anchor!.column! } }
  }
  if (Object.keys(schedules).length) {
    await writeAppPart(ctx, PART.schedules, { version: 1, items: schedules })
    ctx.report.info('Scheduled refresh', `${plural(Object.keys(schedules).length, 'refresh schedule')} saved in the file for this app; Excel does not run them`)
  }
  if (lostSchedules) ctx.report.dropped('Scheduled refresh', `${plural(lostSchedules, 'schedule')} for pivot tables that no longer exist were left out`)

  const alerts: Record<string, unknown> = {}
  for (const [id, raw] of Object.entries(itemsOf(ctx.resources[ALERTS_RESOURCE]))) {
    const rule = readRule(raw, id)
    if (!rule) continue
    if (rule.target.kind === 'cell') {
      const { sheetId, ...target } = rule.target
      alerts[id] = { ...rule, target: { ...target, sheet: nameOf(sheetId) ?? '' } }
    } else alerts[id] = rule
  }
  if (Object.keys(alerts).length) {
    await writeAppPart(ctx, PART.alerts, { version: 1, items: alerts })
    ctx.report.info('Alerts', `${plural(Object.keys(alerts).length, 'alert rule')} saved in the file for this app; Excel has no alerts`)
  }

  const timelines: Record<string, unknown> = {}
  for (const [id, raw] of Object.entries(itemsOf(ctx.resources[TIMELINE_RESOURCE]))) {
    const timeline = readTimeline(raw, id)
    const sheet = timeline ? nameOf(timeline.sheetId) : undefined
    if (!timeline || sheet === undefined) continue
    const { sheetId: _sheetId, ...rest } = timeline
    timelines[id] = { ...rest, sheet }
  }
  if (Object.keys(timelines).length) {
    await writeAppPart(ctx, PART.timelines, { version: 1, items: timelines })
    ctx.report.info('Timelines', `${plural(Object.keys(timelines).length, 'timeline')} saved in the file for this app; Excel shows the header rows and their TL_ names as ordinary cells and names, and PERIOD.*, FY and FQ formulas as their last values`)
  }

  const branches = readBranches(ctx.resources[BRANCHES_RESOURCE])
  if (!isEmptyBranches(branches)) {
    await writeAppPart(ctx, PART.branches, branches)
    ctx.report.info('Branches', `The branch list (${plural(branches.branches.length, 'branch')}) was saved for this app; the branches' saved states are kept only in .sheet files and in Version History on this computer`)
  }

  const audit = readAuditState(ctx.resources[AUDIT_TRAIL_RESOURCE])
  if (!isEmptyAuditState(audit)) {
    await writeAppPart(ctx, PART.auditTrail, toPortable(audit, nameOf))
    const signoffs = Object.keys(audit.signoffs).length
    const logged = Object.keys(audit.edits).length
    ctx.report.info('Sign-off history', `The sign-off chain (${plural(signoffs, 'sign-off')}) and the input change log (${plural(logged, 'logged change')}) were saved for this app; Excel ignores them. The signed versions themselves stay in Version History on this computer. Sign-off history is complete only in .sheet files and in this app.`)
  }

  // Budget collection and the rolling forecast (src/finance/budgets, src/finance/rolling).
  await exportPlanningParts(ctx)
}

// ------------------------------------------------------------------ import

/** Runs after pivots (pivot schedules find their pivot by its cell) and after checks. */
export async function importAppData(ctx: ImportContext): Promise<void> {
  const idOf = (name: unknown) => (typeof name === 'string' ? ctx.sheets.find((sheet) => sheet.name.toLowerCase() === name.toLowerCase())?.id : undefined)
  const damaged = (part: string) => ctx.report.dropped(part, `The workbook's ${part.toLowerCase()} could not be read (the part is damaged)`)

  const rawPlugins = await readAppPart(ctx, PART.plugins)
  if (rawPlugins === null) damaged('Plugins')
  else if (rawPlugins !== undefined) {
    const listed = isObject(rawPlugins) && Array.isArray(rawPlugins.plugins) ? rawPlugins.plugins.length : 0
    const plugins = readPlugins(rawPlugins)
    if (plugins.plugins.length) {
      ctx.resources[PLUGINS_RESOURCE] = plugins
      ctx.report.info('Plugins', `${plural(plugins.plugins.length, 'workbook plugin')} read; they run only after you choose "Enable plugins"`)
    }
    if (listed > plugins.plugins.length) ctx.report.dropped('Plugins', `${plural(listed - plugins.plugins.length, 'plugin')} failed the safety checks and ${listed - plugins.plugins.length === 1 ? 'was' : 'were'} left out`)
  }

  const rawSchedules = await readAppPart(ctx, PART.schedules)
  if (rawSchedules === null) damaged('Scheduled refresh')
  else if (rawSchedules !== undefined) {
    const items: Record<string, Schedule> = {}
    let lost = 0
    for (const [key, raw] of Object.entries(itemsOf(rawSchedules)).slice(0, 2000)) {
      const parsed = parseKey(key)
      const schedule = readSchedule(raw)
      if (!parsed || !schedule) continue
      if (parsed.kind !== 'pivot') {
        items[key] = schedule
        continue
      }
      const at = isObject(raw) && isObject(raw.pivot) ? raw.pivot : null
      const sheetId = at ? idOf(at.sheet) : undefined
      const pivot = sheetId ? pivotsOf(ctx.resources).find((p) => p.anchor?.sheetId === sheetId && p.anchor.row === at!.row && p.anchor.column === at!.column) : undefined
      if (pivot) items[`pivot:${pivot.id}`] = schedule
      else lost++
    }
    if (Object.keys(items).length) {
      ctx.resources[SCHEDULES_RESOURCE] = { version: 1, items } satisfies Keyed<Schedule>
      ctx.report.info('Scheduled refresh', `${plural(Object.keys(items).length, 'refresh schedule')} read; nothing refreshes until you allow automatic refresh for this workbook`)
    }
    if (lost) ctx.report.dropped('Scheduled refresh', `${plural(lost, 'schedule')} for pivot tables that are not in the file any more ${lost === 1 ? 'was' : 'were'} left out`)
  }

  const rawAlerts = await readAppPart(ctx, PART.alerts)
  if (rawAlerts === null) damaged('Alerts')
  else if (rawAlerts !== undefined) {
    const items: Record<string, AlertRule> = {}
    let lost = 0
    for (const [id, raw] of Object.entries(itemsOf(rawAlerts)).slice(0, 2000)) {
      let candidate = raw
      if (isObject(raw) && isObject(raw.target) && raw.target.kind === 'cell') {
        const { sheet, ...target } = raw.target
        const sheetId = idOf(sheet)
        if (!sheetId) {
          lost++
          continue
        }
        candidate = { ...raw, target: { ...target, sheetId } }
      }
      const rule = readRule(candidate, id)
      if (rule) items[id] = rule
    }
    if (Object.keys(items).length) {
      ctx.resources[ALERTS_RESOURCE] = { version: 1, items } satisfies Keyed<AlertRule>
      ctx.report.info('Alerts', `${plural(Object.keys(items).length, 'alert rule')} read`)
    }
    if (lost) ctx.report.dropped('Alerts', `${plural(lost, 'alert rule')} watching a sheet that is not in the file ${lost === 1 ? 'was' : 'were'} left out`)
  }

  const rawTimelines = await readAppPart(ctx, PART.timelines)
  if (rawTimelines === null) damaged('Timelines')
  else if (rawTimelines !== undefined) {
    const items: Record<string, Timeline> = {}
    let lost = 0
    for (const [id, raw] of Object.entries(itemsOf(rawTimelines)).slice(0, 100)) {
      const sheetId = isObject(raw) ? idOf(raw.sheet) : undefined
      const timeline = sheetId && isObject(raw) ? readTimeline({ ...raw, sheetId }, id) : null
      if (timeline) items[id] = timeline
      else lost++
    }
    if (Object.keys(items).length) {
      ctx.resources[TIMELINE_RESOURCE] = { version: 1, items } satisfies Keyed<Timeline>
      ctx.report.info('Timelines', `${plural(Object.keys(items).length, 'timeline')} read`)
    }
    if (lost) ctx.report.dropped('Timelines', `${plural(lost, 'timeline')} on a sheet that is not in the file (or damaged) ${lost === 1 ? 'was' : 'were'} left out`)
  }

  const rawBranches = await readAppPart(ctx, PART.branches)
  if (rawBranches === null) damaged('Branches')
  else if (rawBranches !== undefined) {
    const branches = readBranches(rawBranches)
    if (!isEmptyBranches(branches)) {
      ctx.resources[BRANCHES_RESOURCE] = branches
      ctx.report.info('Branches', `The branch list (${plural(branches.branches.length, 'branch')}) was read; the branches' saved states come from Version History on this computer (a .sheet file carries them too)`)
    }
  }

  const rawAudit = await readAppPart(ctx, PART.auditTrail)
  if (rawAudit === null) damaged('Sign-off history')
  else if (rawAudit !== undefined) {
    const audit = fromPortable(rawAudit, (name) => idOf(name))
    if (!isEmptyAuditState(audit)) {
      ctx.resources[AUDIT_TRAIL_RESOURCE] = audit
      ctx.report.info('Sign-off history', `${plural(Object.keys(audit.signoffs).length, 'sign-off')} and ${plural(Object.keys(audit.edits).length, 'logged input change')} read`)
    }
  }

  // Budget collection and the rolling forecast (src/finance/budgets, src/finance/rolling).
  await importPlanningParts(ctx)
}
