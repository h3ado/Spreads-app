import { readFileSync } from 'node:fs'
import { describe, expect, it } from 'vitest'
import * as core from '../../electron/core.cjs'

describe('alerts:notify', () => {
  it('takes title, body and a rule id, all strings, as plain one-line text', () => {
    expect(core.validateAlertNotification({ title: 'Spreadsheet alert', body: 'Big: Data!A1 = 150', id: 'alert-1x' })).toEqual({ title: 'Spreadsheet alert', body: 'Big: Data!A1 = 150', id: 'alert-1x' })
    expect(core.validateAlertNotification({ title: 'T‮', body: 'a\r\nb\u0007c', id: 'r' })).toEqual({ title: 'T', body: 'a b c', id: 'r' })
  })

  it('refuses anything else', () => {
    for (const bad of [null, 'text', [], { title: 1, body: 'b', id: 'r' }, { title: 't', body: {}, id: 'r' }, { title: 't', body: 'b' }, { title: 't', body: 'b', id: '../x' }, { title: 't', body: 'b', id: 'x'.repeat(65) }, { title: '', body: 'b', id: 'r' }, { title: '\u0000', body: 'b', id: 'r' }]) {
      expect(core.validateAlertNotification(bad)).toBeNull()
    }
    // Far over the limits: refused rather than cut.
    expect(core.validateAlertNotification({ title: 't', body: 'b'.repeat(10_000), id: 'r' })).toBeNull()
  })

  it('caps the text it accepts', () => {
    const valid = core.validateAlertNotification({ title: 't'.repeat(200), body: 'b'.repeat(500), id: 'r' })
    expect([...valid!.title].length).toBe(core.ALERT_TITLE_MAX)
    expect([...valid!.body].length).toBe(core.ALERT_BODY_MAX)
  })

  it('background:work takes only a boolean', () => {
    expect(core.validateBackgroundWork(true)).toBe(true)
    expect(core.validateBackgroundWork(false)).toBe(false)
    for (const bad of [1, 'true', null, undefined, {}]) expect(core.validateBackgroundWork(bad)).toBeNull()
  })

  it('the shell checks the sender and the arguments of both channels', () => {
    const main = readFileSync(new URL('../../electron/main.cjs', import.meta.url), 'utf8')
    for (const channel of ['alerts:notify', 'background:work']) {
      const at = main.indexOf(`ipcMain.on('${channel}'`)
      expect(at).toBeGreaterThan(0)
      const body = main.slice(at, at + 600)
      expect(body).toContain('stateOf(event)')
      expect(body).toMatch(/core\.validate(AlertNotification|BackgroundWork)\(raw\)/)
    }
    const preload = readFileSync(new URL('../../electron/preload.cjs', import.meta.url), 'utf8')
    expect(preload).toContain("ipcRenderer.send('alerts:notify', request)")
    expect(preload).not.toMatch(/exposeInMainWorld\([^)]*ipcRenderer\s*[,)]/)
  })
})
