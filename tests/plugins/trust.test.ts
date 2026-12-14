import type { IWorkbookData } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { decodeFile, encodeFile } from '../../src/io/index'
import type { PluginManager } from '../../src/plugins/manager'
import { PLUGINS_RESOURCE, readPlugins } from '../../src/plugins/store'
import { resetProvenance, setProvenance } from '../../src/security/provenance'
import type { HeadlessEngine } from '../parity/engine'
import { engineWith, evaluateActive, exampleText, managerOn, rawManifest } from './helpers'

let engine: HeadlessEngine | null = null
let manager: PluginManager | null = null
afterEach(() => {
  manager?.dispose()
  manager = null
  engine?.dispose()
  engine = null
  resetProvenance()
})

/** A workbook (as a file would bring it) carrying the example plugin, with a formula using it. */
function workbookWithPlugin(id: string, plugins: unknown[] = [{ manifest: JSON.parse(exampleText()), enabled: true }]): Partial<IWorkbookData> {
  return {
    id,
    sheetOrder: ['s1'],
    sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 3000, columnCount: 100, cellData: { 0: { 0: { v: 'a b c' }, 1: { f: '=TEXTTOOLS.WORDCOUNT(A1)' } } } } },
    resources: [{ name: PLUGINS_RESOURCE, data: JSON.stringify({ version: 1, plugins }) }],
  }
}

function open(e: HeadlessEngine, data: Partial<IWorkbookData>, provenance: 'new' | 'file' | 'collab') {
  setProvenance(data.id!, provenance)
  e.univerAPI.disposeUnit(e.univerAPI.getActiveWorkbook()!.getId())
  e.univerAPI.createWorkbook(data)
}

describe('plugins carried by a workbook', () => {
  it('do not run in a workbook from a file until the user approves them', async () => {
    engine = engineWith()
    const made = managerOn(engine)
    manager = made.manager
    open(engine, workbookWithPlugin('from-file'), 'file')
    await manager.ready()
    expect(manager.entries()).toMatchObject([{ key: 'workbook:com.example.texttools', status: 'waiting' }])
    // No sandbox was even started, and the function is unknown.
    expect(made.workers).toHaveLength(0)
    expect(await evaluateActive(engine, '=TEXTTOOLS.WORDCOUNT("x y")')).toBe('#NAME?')

    manager.approveWorkbook()
    await manager.ready()
    expect(manager.entries()[0].status).toBe('running')
    expect(made.workers).toHaveLength(1)
    expect(await evaluateActive(engine, '=TEXTTOOLS.WORDCOUNT("x y")')).toBe(2)
  })

  it('run in a workbook started here', async () => {
    engine = engineWith()
    const made = managerOn(engine)
    manager = made.manager
    open(engine, workbookWithPlugin('mine'), 'new')
    await manager.ready()
    expect(manager.entries()[0].status).toBe('running')
  })

  it('wait again when a shared workbook\'s plugin changes', async () => {
    engine = engineWith()
    const made = managerOn(engine)
    manager = made.manager
    open(engine, workbookWithPlugin('shared'), 'collab')
    await manager.ready()
    manager.approveWorkbook()
    await manager.ready()
    expect(manager.entries()[0].status).toBe('running')
    // A collaborator ships a new version that also asks for the network.
    const changed = { ...JSON.parse(exampleText()), version: '1.1.0', permissions: ['read-workbook', 'write-workbook', 'ui', 'network'] }
    made.store.set('shared', { version: 1, plugins: [{ manifest: readPlugins({ plugins: [{ manifest: changed }] }).plugins[0].manifest, enabled: true }] })
    await manager.ready()
    expect(manager.entries()[0]).toMatchObject({ status: 'waiting' })
    expect(manager.runtime('workbook:com.example.texttools')).toBeNull()
  })

  it('travel with the file, re-checked when read', async () => {
    engine = engineWith()
    const made = managerOn(engine)
    manager = made.manager
    setProvenance('wb', 'new')
    const prepared = await manager.prepare(exampleText())
    if (!prepared.ok) throw new Error('example did not parse')
    expect(prepared.plans.workbook).toMatchObject({ kind: 'new' })
    expect(await manager.install(prepared.manifest, 'workbook')).toBeNull()
    const snapshot = engine.univerAPI.getActiveWorkbook()!.save()
    const bytes = await encodeFile('sheet', snapshot)
    const reopened = await decodeFile('again.sheet', bytes)
    expect(readPlugins(JSON.parse(reopened.resources!.find((r) => r.name === PLUGINS_RESOURCE)!.data)).plugins[0].manifest.id).toBe('com.example.texttools')
    // A damaged or hostile manifest in a file is dropped, never the workbook.
    const hostile = readPlugins({ plugins: [{ manifest: rawManifest({ name: '<img src=x onerror=alert(1)>' }) }, 'junk', { manifest: JSON.parse(exampleText()), enabled: false }] })
    expect(hostile.plugins.map((p) => [p.manifest.id, p.enabled])).toEqual([['com.example.texttools', false]])
  })
})
