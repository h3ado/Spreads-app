import type { Injector, IWorkbookData } from '@univerjs/presets'
import { IUniverInstanceService } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import type { ChecksSummary } from '../../src/checks/model'
import { ALERTS_RESOURCE, type AlertRule, readRule, ruleDefinition, SET_ALERT_MUTATION } from '../../src/alerts/model'
import { AlertsService, type ChecksPort } from '../../src/alerts/service'
import { unseenAlerts } from '../../src/alerts/status'
import { emitScheduledRun } from '../../src/schedule/events'
import { resetProvenance, setProvenance } from '../../src/security/provenance'
import { KeyedResourceStore } from '../../src/util/keyed-resource'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

let engine: HeadlessEngine | null = null
const disposers: Array<() => void> = []
afterEach(() => {
  disposers.splice(0).forEach((d) => d())
  engine?.dispose()
  engine = null
  resetProvenance()
})

const wait = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms))

function open(options: { provenance?: 'new' | 'file'; notificationsOn?: boolean; checks?: ChecksPort | null } = {}) {
  setProvenance('book', options.provenance ?? 'new')
  engine = createHeadlessEngine({ workbook: { id: 'book', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Data', rowCount: 100, columnCount: 10 } } } as Partial<IWorkbookData> })
  const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
  injector.get(IUniverInstanceService).focusUnit('book')
  const store = new KeyedResourceStore<AlertRule>(injector, { resource: ALERTS_RESOURCE, mutation: SET_ALERT_MUTATION, read: (raw, id) => readRule(raw, id), definition: ruleDefinition })
  const toasts: string[] = []
  const notifications: Array<{ title: string; body: string; id: string }> = []
  const service = new AlertsService(engine.univerAPI, store, {
    checks: () => options.checks ?? null,
    delay: 20,
    toast: (text) => toasts.push(text),
    notify: (title, body, id) => {
      notifications.push({ title, body, id })
      return true
    },
    notificationsOn: () => options.notificationsOn ?? false,
  })
  disposers.push(() => service.dispose(), () => store.dispose())
  const sheet = engine.univerAPI.getActiveWorkbook()!.getActiveSheet()
  const type = async (address: string, value: unknown) => {
    sheet.getRange(address).setValue(value as never)
    await engine!.univerAPI.getFormula().onCalculationResultApplied(5000).catch(() => undefined)
    await wait(60)
  }
  return { service, store, toasts, notifications, type, sheet }
}

describe('alerts service', () => {
  it('A1 goes above 100: 150 fires, 160 does not, 50 then 120 fires again', async () => {
    const { service, toasts, type } = open()
    expect(service.save({ name: 'Big', target: { kind: 'cell', sheetId: 's1', row: 0, column: 0 }, condition: { kind: 'above', threshold: 100 }, message: 'Check the order' })).toBeNull()
    await wait(60)
    await type('A1', 150)
    expect(service.entries().map((e) => [e.before, e.after])).toEqual([['(blank)', '150']])
    expect(toasts[0]).toContain('Big')
    expect(toasts[0]).toContain('Check the order')
    await type('A1', 160)
    expect(service.entries().length).toBe(1)
    await type('A1', 50)
    await type('A1', 120)
    expect(service.entries().map((e) => e.after)).toEqual(['120', '150'])
    expect(service.entries()[0]).toMatchObject({ target: 'Data!A1', before: '50', message: 'Check the order', notified: 'off' })
    expect(service.unseenCount()).toBe(2)
    expect(unseenAlerts()).toBe(2)
    service.markSeen()
    expect(unseenAlerts()).toBe(0)
  })

  it('follows formulas and errors, and defined names', async () => {
    const { service, type } = open()
    await type('B1', 1)
    await type('B2', '=1/B1')
    engine!.univerAPI.getActiveWorkbook()!.insertDefinedName('Ratio', 'Data!$B$2')
    service.save({ id: 'err', name: 'Broken', target: { kind: 'name', name: 'Ratio' }, condition: { kind: 'error' } })
    await wait(60)
    await type('B1', 0)
    expect(service.entries()).toMatchObject([{ ruleId: 'err', target: 'Ratio (Data!B2)', after: '#DIV/0!' }])
  })

  it('a spreadsheet test that becomes FALSE, re-checked after scheduled refreshes', async () => {
    let status: 'pass' | 'fail' = 'pass'
    const summary = (): ChecksSummary => ({ passed: 0, failed: 0, errors: 0, warnings: 0, invalid: 0, at: 0, elapsedMs: 0, results: [{ id: 't1', name: 'Totals tie', kind: 'sum', severity: 'error', status, detail: '', cells: [], failed: 0 }] })
    const { service } = open({ checks: { results: summary, rules: () => [{ id: 't1', name: 'Totals tie' }] } })
    service.save({ name: 'Totals', target: { kind: 'check', checkId: 't1' }, condition: { kind: 'becomes', value: false } })
    await wait(60)
    status = 'fail'
    emitScheduledRun({ unitId: 'book', results: { 'connection:c': true } })
    await wait(60)
    expect(service.entries()).toMatchObject([{ target: 'Test: Totals tie', before: 'TRUE', after: 'FALSE' }])
  })

  it('a workbook started here sends system notifications with only name, address and value', async () => {
    const { service, notifications, type } = open({ notificationsOn: true })
    service.save({ id: 'r1', name: 'Big', target: { kind: 'cell', sheetId: 's1', row: 0, column: 0 }, condition: { kind: 'changes' }, message: 'secret message' })
    await wait(60)
    await type('A1', 'y'.repeat(300))
    expect(notifications).toHaveLength(1)
    expect(notifications[0].id).toBe('r1')
    expect(notifications[0].body).not.toContain('secret')
    expect(notifications[0].body.startsWith('Big: Data!A1 = ')).toBe(true)
    expect([...notifications[0].body.split(' = ')[1]].length).toBe(100)
  })

  it('a workbook from a file shows alerts in the app but no system notification until allowed', async () => {
    const { service, notifications, toasts, type } = open({ provenance: 'file', notificationsOn: true })
    service.save({ id: 'r1', name: 'Big', target: { kind: 'cell', sheetId: 's1', row: 0, column: 0 }, condition: { kind: 'above', threshold: 1 } })
    await wait(60)
    await type('A1', 5)
    expect(toasts).toHaveLength(1)
    expect(notifications).toHaveLength(0)
    expect(service.entries()[0].notified).toBe('workbook')
    expect(service.notificationsTrusted()).toBe(false)
    service.allowNotifications()
    await type('A1', 0)
    await type('A1', 6)
    expect(notifications).toHaveLength(1)
  })

  it('a new or edited rule takes the current value as its baseline; off rules are skipped', async () => {
    const { service, type } = open()
    await type('A1', 500)
    service.save({ id: 'r', name: 'Big', target: { kind: 'cell', sheetId: 's1', row: 0, column: 0 }, condition: { kind: 'above', threshold: 100 } })
    await wait(60)
    expect(service.entries()).toEqual([])
    service.setEnabled('r', false)
    await type('A1', 0)
    await type('A1', 600)
    expect(service.entries()).toEqual([])
    service.setEnabled('r', true)
    await wait(60)
    await type('A1', 0)
    await type('A1', 700)
    expect(service.entries().length).toBe(1)
  })
})
