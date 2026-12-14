import { afterEach, describe, expect, it, vi } from 'vitest'

const recorded: Array<{ kind: string; message: string }> = []
vi.mock('../../src/diagnostics', () => ({
  recordError: (kind: string, reason: unknown) => recorded.push({ kind, message: reason instanceof Error ? reason.message : String(reason) }),
}))

const { resetProvenance, setProvenance } = await import('../../src/security/provenance')
const { engineWith, managerOn, manifest, rawManifest, runtime } = await import('./helpers')
type Engine = ReturnType<typeof engineWith>
type Manager = ReturnType<typeof managerOn>['manager']

let engine: Engine | null = null
let manager: Manager | null = null
afterEach(() => {
  manager?.dispose()
  manager = null
  engine?.dispose()
  engine = null
  recorded.length = 0
  resetProvenance()
})

const commands = { commands: [{ id: 'go', title: 'Go', shortName: 'Go', tooltip: 'Go' }] }

describe('a misbehaving plugin', () => {
  it('is stopped when its top level throws, and reported', async () => {
    setProvenance('wb', 'new')
    engine = engineWith()
    const made = managerOn(engine)
    manager = made.manager
    const prepared = await manager.prepare(JSON.stringify(rawManifest({ source: 'throw new Error("broken on purpose")' })))
    if (!prepared.ok) throw new Error(prepared.errors.join())
    expect(await manager.install(prepared.manifest, 'user')).toBeNull()
    expect(manager.entries()[0]).toMatchObject({ status: 'stopped' })
    expect(manager.entries()[0].error).toMatch(/failed to load.*broken on purpose/)
    expect(made.workers[0].terminated).toBe(true)
    expect(recorded).toEqual([{ kind: 'plugin', message: expect.stringMatching(/^Plugin com\.example\.probe 1\.0\.0 stopped \(load\)/) }])
  })

  it('is stopped when a command throws; the workbook keeps what it did and the app carries on', async () => {
    engine = engineWith({ A1: 'a' })
    const { runtime: r, workers, stops } = runtime(engine, manifest({
      permissions: ['write-workbook', 'ui'],
      contributes: commands,
      source: `plugin.onCommand('go', async ({ workbook }) => { await workbook.getWorksheet('Sheet1').getRange('A1').setValue('changed'); throw new TypeError('oops') })`,
    }))
    await r.start()
    const outcome = await r.invoke('command', 'go')
    expect(outcome.ok).toBe(false)
    expect(r.state).toBe('stopped')
    expect(stops[0]).toMatch(/^error: It failed.*oops/)
    expect(workers[0].terminated).toBe(true)
    expect(engine.get('A1')).toBe('changed')
    // Using it again is refused politely.
    expect(await r.invoke('command', 'go')).toMatchObject({ ok: false, error: expect.stringMatching(/is stopped/) })
  })

  it('is stopped when a command runs past the time limit', async () => {
    engine = engineWith()
    const { runtime: r, workers, stops } = runtime(engine, manifest({ permissions: ['ui'], contributes: commands, source: `plugin.onCommand('go', () => new Promise(() => {}))` }), { invokeTimeoutMs: 100 })
    await r.start()
    const outcome = await r.invoke('command', 'go')
    expect(outcome).toMatchObject({ ok: false, error: expect.stringMatching(/time limit/) })
    expect(stops[0]).toMatch(/^timeout:/)
    expect(workers[0].terminated).toBe(true)
  })

  it('is stopped when loading never finishes', async () => {
    engine = engineWith()
    const { runtime: r, stops } = runtime(engine, manifest({ source: 'await new Promise(() => {})' }), { loadTimeoutMs: 100 })
    const outcome = await r.start()
    expect(outcome.ok).toBe(false)
    expect(stops[0]).toMatch(/^timeout: It took longer than/)
  })

  it('gives #VALUE! for a function that throws, and stops a function stuck past its limit without touching other plugins', async () => {
    setProvenance('wb', 'new')
    engine = engineWith()
    const made = managerOn(engine, { timeouts: { callMs: 150 } })
    manager = made.manager
    const install = async (raw: Record<string, unknown>) => {
      const prepared = await manager!.prepare(JSON.stringify(rawManifest(raw)))
      if (!prepared.ok) throw new Error(prepared.errors.join())
      expect(await manager!.install(prepared.manifest, 'user')).toBeNull()
    }
    await install({ id: 'com.example.stuck', name: 'Stuck', contributes: { functions: [{ name: 'WAIT' }, { name: 'FAIL' }] }, source: "plugin.registerFunction('WAIT', () => new Promise(() => {}))\nplugin.registerFunction('FAIL', () => { throw new Error('bad input') })" })
    await install({ id: 'com.example.fine', name: 'Fine', contributes: { functions: [{ name: 'ONE' }] }, source: "plugin.registerFunction('ONE', () => 1)" })
    expect(await engine.evaluate('=STUCK.FAIL()')).toBe('#VALUE!')
    expect(manager.entries()[0].status).toBe('running')
    expect(await engine.evaluate('=STUCK.WAIT()')).toBe('#VALUE!')
    expect(manager.entries()[0]).toMatchObject({ status: 'stopped', error: expect.stringMatching(/STUCK.WAIT took longer/) })
    expect(recorded.map((r) => r.kind)).toEqual(['plugin'])
    expect(await engine.evaluate('=FINE.ONE()')).toBe(1)
    expect(manager.entries()[1].status).toBe('running')
    // Reload brings it back.
    await manager.reload('user:com.example.stuck')
    expect(manager.entries()[0].status).toBe('running')
  })

  it('cannot reach the page, storage or other code from its sandbox', async () => {
    engine = engineWith()
    const probes = ['fetch("https://example.com")', 'indexedDB.open("x")', 'eval("1")', 'Function("return 1")()', 'importScripts("x.js")', 'setTimeout("1", 0)']
    const source = `plugin.onCommand('go', async () => {\n${probes.map((p) => `try { await (${p}); console.log('allowed ${p.slice(0, 8)}') } catch (e) { console.log('blocked') }`).join('\n')}\n})`
    const { runtime: r } = runtime(engine, manifest({ permissions: ['ui'], contributes: commands, source }))
    await r.start()
    await r.invoke('command', 'go')
    expect(r.output).toEqual(probes.map(() => 'log: blocked'))
  })
})
