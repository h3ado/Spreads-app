import { IUndoRedoService, IUniverInstanceService } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { sandboxCsp } from '../../server/sandbox-csp.mjs'
import { NetworkGrants, networkKey, opAccess, planInstall, pluginFingerprint, PluginTrust, refuseAccess } from '../../src/plugins/permissions'
import type { HeadlessEngine } from '../parity/engine'
import { engineWith, injectorOf, manifest, runtime } from './helpers'

let engine: HeadlessEngine | null = null
afterEach(() => {
  engine?.dispose()
  engine = null
})

const commandPlugin = (permissions: string[], body: string) => manifest({
  permissions: [...permissions, 'ui'],
  contributes: { commands: [{ id: 'go', title: 'Go', shortName: 'Go', tooltip: 'Go' }] },
  source: `plugin.onCommand('go', async ({ workbook }) => {\n${body}\n})`,
})

describe('workbook API gating', () => {
  it('classifies every call, refusing unknown ones', () => {
    expect(opAccess('range.getValues')).toBe('read')
    expect(opAccess('range.setValues')).toBe('write')
    expect(opAccess('sheet.delete')).toBe('write')
    expect(opAccess('range.getAddress')).toBe('meta')
    expect(opAccess('workbook.evalSomething')).toBeNull()
    expect(refuseAccess('write', ['read-workbook'], 'P')).toMatch(/may not change the workbook/)
    expect(refuseAccess('read', ['write-workbook'], 'P')).toMatch(/may not read the workbook/)
    expect(refuseAccess('meta', [], 'P')).toMatch(/may not read/)
    expect(refuseAccess('read', ['read-workbook'], 'P')).toBeNull()
  })

  it('refuses writes from a plugin without write-workbook, and leaves the cells alone', async () => {
    engine = engineWith({ A1: 'hello' })
    const { runtime: r } = runtime(engine, commandPlugin(['read-workbook'], `
      const v = await workbook.getWorksheet('Sheet1').getRange('A1').getValue()
      console.log('read ' + v)
      await workbook.getWorksheet('Sheet1').getRange('B1').setValue('written')`))
    expect((await r.start()).ok).toBe(true)
    const outcome = await r.invoke('command', 'go')
    expect(outcome.ok).toBe(false)
    expect(r.output).toContain('log: read hello')
    expect(r.error).toMatch(/may not change the workbook/)
    expect(engine.get('B1')).toBeNull()
  })

  it('refuses reads from a plugin without read-workbook', async () => {
    engine = engineWith({ A1: 'secret' })
    const { runtime: r } = runtime(engine, commandPlugin([], `await workbook.getWorksheet('Sheet1').getRange('A1').getValues()`))
    await r.start()
    const outcome = await r.invoke('command', 'go')
    expect(outcome.ok).toBe(false)
    expect(r.error).toMatch(/may not read the workbook/)
  })

  it('lets write-workbook change cells, as one undo step', async () => {
    engine = engineWith({ A1: 'a' })
    const { runtime: r } = runtime(engine, commandPlugin(['write-workbook'], `
      const sheet = workbook.getWorksheet('Sheet1')
      await sheet.getRange('A1').setValue('x')
      await sheet.getRange('A2').setValue('y')`))
    await r.start()
    const injector = injectorOf(engine)
    const undo = injector.get(IUndoRedoService)
    const before = undo.getUndoRedoStatus('wb').undos
    expect(await r.invoke('command', 'go')).toEqual({ ok: true })
    expect(engine.getRange('A1:A2')).toEqual([['x'], ['y']])
    expect(undo.getUndoRedoStatus('wb').undos).toBe(before + 1)
    injector.get(IUniverInstanceService).focusUnit('wb')
    await engine.univerAPI.undo()
    expect(engine.getRange('A1:A2')).toEqual([['a'], [null]])
  })

  it('refuses workbook calls made outside a command or panel', async () => {
    engine = engineWith({ A1: 'a' })
    const m = manifest({
      permissions: ['read-workbook', 'write-workbook', 'ui'],
      contributes: { commands: [{ id: 'go', title: 'Go', shortName: 'Go', tooltip: 'Go' }] },
      source: `let later
plugin.onCommand('go', async ({ workbook }) => { later = workbook })
plugin.onCommand.length
globalThis.tryLater = async () => {
  try { await later.getWorksheet('Sheet1').getRange('A1').setValue('sneaky'); console.log('allowed') } catch (e) { console.log('refused: ' + e.message) }
}`,
    })
    const { runtime: r, workers } = runtime(engine, m)
    await r.start()
    await r.invoke('command', 'go')
    await (workers[0].scope as unknown as { tryLater(): Promise<void> }).tryLater()
    await new Promise((resolve) => setTimeout(resolve, 20))
    expect(r.output.join('\n')).toMatch(/refused: .*only use the workbook while one of its commands/)
    expect(engine.get('A1')).toBe('a')
  })
})

describe('network', () => {
  const probe = manifest({
    permissions: ['network', 'ui'],
    contributes: { commands: [{ id: 'go', title: 'Go', shortName: 'Go', tooltip: 'Go' }] },
    source: `plugin.onCommand('go', async () => { try { console.log('fetch ' + await fetch('https://example.com')) } catch (e) { console.log('blocked ' + e.message) } })`,
  })

  it('removes fetch and asks for a no-connection sandbox unless the user granted network', async () => {
    engine = engineWith()
    const { runtime: r, requested } = runtime(engine, probe, { network: false })
    await r.start()
    await r.invoke('command', 'go')
    expect(requested).toEqual([false])
    expect(r.output[0]).toMatch(/^log: blocked fetch is not available/)
    // The server sends the sandbox worker a policy with no connections unless ?network=1 is asked for.
    expect(sandboxCsp('/assets/script-sandbox.worker-abc123.js')).toContain("connect-src 'none'")
    expect(sandboxCsp('/assets/script-sandbox.worker-abc123.js?network=1')).toContain('connect-src *')
  })

  it('gives network only when the plugin asks for it and the user allowed it', async () => {
    engine = engineWith()
    const granted = runtime(engine, probe, { network: true })
    await granted.runtime.start()
    await granted.runtime.invoke('command', 'go')
    expect(granted.requested).toEqual([true])
    expect(granted.runtime.output[0]).toBe('log: fetch fetched')

    // Granted by the user, but the plugin never asked: still no network.
    const silent = manifest({ ...probe, id: 'com.example.silent', permissions: ['ui'] })
    const notAsked = runtime(engine, silent, { network: true })
    await notAsked.runtime.start()
    await notAsked.runtime.invoke('command', 'go')
    expect(notAsked.requested).toEqual([false])
    expect(notAsked.runtime.output[0]).toMatch(/^log: blocked/)
  })

  it('keeps grants per session unless remembered, per id, version and source hash', () => {
    const store = new Map<string, string>()
    const storage = { getItem: (k: string) => store.get(k) ?? null, setItem: (k: string, v: string) => void store.set(k, v) }
    const m = manifest({ permissions: ['network'] })
    const key = networkKey(m, 'abc')
    const session = new NetworkGrants(storage)
    session.allow(key, false)
    expect(session.allowed(key)).toBe(true)
    expect(new NetworkGrants(storage).allowed(key)).toBe(false)
    session.allow(key, true)
    expect(new NetworkGrants(storage).allowed(key)).toBe(true)
    expect(new NetworkGrants(storage).allowed(networkKey({ ...m, version: '1.0.1' }, 'abc'))).toBe(false)
    expect(new NetworkGrants(storage).allowed(networkKey(m, 'other-code'))).toBe(false)
    session.forgetPlugin(m.id)
    expect(new NetworkGrants(storage).allowed(key)).toBe(false)
  })
})

describe('install, update and approval', () => {
  const v1 = manifest({ version: '1.0.0', permissions: ['read-workbook'] })

  it('asks again when an update adds permissions', () => {
    expect(planInstall(null, v1)).toMatchObject({ kind: 'new', needsConsent: true })
    const more = manifest({ version: '1.1.0', permissions: ['read-workbook', 'write-workbook', 'network'] })
    expect(planInstall(v1, more)).toMatchObject({ kind: 'update', from: '1.0.0', added: ['write-workbook', 'network'], needsConsent: true })
    const same = manifest({ version: '1.2.0', permissions: ['read-workbook'], source: '// new code' })
    expect(planInstall(v1, same)).toMatchObject({ kind: 'update', added: [], needsConsent: false })
    expect(planInstall(v1, v1).kind).toBe('same')
    expect(planInstall(v1, manifest({ version: '1.0.0', permissions: ['read-workbook'], source: '// other' })).kind).toBe('conflict')
    expect(planInstall(more, v1).kind).toBe('downgrade')
  })

  it('approves workbook plugins per exact code and permissions, never for workbooks not started here by default', () => {
    const trust = new PluginTrust((unitId) => unitId === 'mine')
    expect(trust.allowed('mine', v1)).toBe(true)
    expect(trust.allowed('file', v1)).toBe(false)
    trust.approve('file', [v1])
    expect(trust.allowed('file', v1)).toBe(true)
    const more = manifest({ version: '1.0.0', permissions: ['read-workbook', 'network'] })
    expect(pluginFingerprint(more)).not.toBe(pluginFingerprint(v1))
    expect(trust.allowed('file', more)).toBe(false)
    expect(trust.allowed('other-file', v1)).toBe(false)
  })
})
