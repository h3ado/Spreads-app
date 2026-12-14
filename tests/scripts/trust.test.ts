import type { FUniver, Injector } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { decodeFile, encodeFile } from '../../src/io/index'
import { resetProvenance, setProvenance } from '../../src/security/provenance'
import { ScriptsController } from '../../src/scripts/controller'
import { SCRIPTS_RESOURCE } from '../../src/scripts/model'
import { ScriptTrust, scriptsFingerprint } from '../../src/scripts/trust'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { vmWorker } from './helpers'

const FUNCTION_SOURCE = '/** @customfunction */ function double(x) { return x * 2 }'

describe('ScriptTrust (permissions kept in memory only)', () => {
  const a = scriptsFingerprint({ scripts: [{ id: '1', name: 'F', language: 'javascript', source: 'one' }] })
  const b = scriptsFingerprint({ scripts: [{ id: '1', name: 'F', language: 'javascript', source: 'two' }] })

  it('trusts only workbooks started here until the user enables the scripts', () => {
    const trust = new ScriptTrust((unitId) => unitId === 'mine')
    expect(trust.scriptsEnabled('mine', a)).toBe(true)
    expect(trust.scriptsEnabled('file', a)).toBe(false)
    trust.enableScripts('file', a)
    expect(trust.scriptsEnabled('file', a)).toBe(true)
    // Network is never on by default, even for the user's own workbook.
    expect(trust.networkAllowed('mine', a)).toBe(false)
  })

  it('carries a permission through the user\'s own edits but not through a collaborator\'s', () => {
    const trust = new ScriptTrust(() => false)
    trust.observe('wb', a, false)
    trust.enableScripts('wb', a)
    trust.setNetwork('wb', a, true)
    trust.observe('wb', b, true)
    expect(trust.scriptsEnabled('wb', b)).toBe(true)
    expect(trust.networkAllowed('wb', b)).toBe(true)
    // A remote change (or a reload with other scripts) asks again.
    trust.observe('wb', a, false)
    expect(trust.scriptsEnabled('wb', a)).toBe(false)
    expect(trust.networkAllowed('wb', a)).toBe(false)
  })
})

describe('a workbook opened from a file', () => {
  let engine: HeadlessEngine | null = null
  let controller: ScriptsController | null = null
  afterEach(() => {
    controller?.dispose()
    controller = null
    engine?.dispose()
    engine = null
    resetProvenance()
  })

  async function cellAfterCalculation(api: FUniver, formula: string): Promise<unknown> {
    const sheet = api.getActiveWorkbook()!.getActiveSheet()
    sheet.getRange('A1').setValue(formula)
    await api.getFormula().onCalculationResultApplied()
    return sheet.getSheet().getCellRaw(0, 0)?.v
  }

  it('opens a .sheet that says allowNetwork:true with network off and its custom functions off until enabled', async () => {
    engine = createHeadlessEngine()
    const api = engine.univerAPI
    const injector = (api as unknown as { _injector: Injector })._injector
    const workers: Array<{ allowNetwork: boolean }> = []
    controller = new ScriptsController(api, injector, (options) => {
      workers.push(options)
      return vmWorker()
    })

    // A hostile file: scripts that "allow" themselves the network and declare a custom function.
    const hostile = await encodeFile('sheet', ({
      id: 'x',
      sheetOrder: ['s'],
      sheets: { s: { id: 's', name: 'S' } },
      resources: [{ name: SCRIPTS_RESOURCE, data: JSON.stringify({ version: 1, allowNetwork: true, scripts: [{ id: 'f', name: 'Functions', language: 'javascript', source: FUNCTION_SOURCE }] }) }],
    } as never))
    const data = await decodeFile('hostile.sheet', hostile)
    api.disposeUnit('parity')
    setProvenance('opened-file', 'file')
    api.createWorkbook({ ...data, id: 'opened-file' })

    expect(controller.store.get('opened-file')).not.toHaveProperty('allowNetwork')
    expect(controller.networkAllowed('opened-file')).toBe(false)
    expect(controller.scriptsEnabled('opened-file')).toBe(false)
    const before = await controller.loadFunctions(true)
    expect(before.functions).toEqual([])
    expect(await cellAfterCalculation(api, '=DOUBLE(21)')).toBe('#NAME?')
    expect(workers.every((w) => w.allowNetwork === false)).toBe(true)

    // The user enables the scripts: the function runs, still without network.
    controller.enableScripts('opened-file')
    const after = await controller.loadFunctions(true)
    expect(after.functions.map((f) => f.name)).toEqual(['DOUBLE'])
    expect(await cellAfterCalculation(api, '=DOUBLE(21)')).toBe(42)
    expect(workers.length).toBeGreaterThan(0)
    expect(workers.every((w) => w.allowNetwork === false)).toBe(true)

    // Network only by the user's choice, and only in memory: saving does not write it.
    controller.setAllowNetwork(true)
    await controller.loadFunctions(true)
    expect(workers.at(-1)?.allowNetwork).toBe(true)
    const saved = api.getActiveWorkbook()!.save()
    expect(saved.resources?.find((r) => r.name === SCRIPTS_RESOURCE)?.data).not.toContain('allowNetwork')
  })

  it('runs custom functions of a workbook started here without asking', async () => {
    engine = createHeadlessEngine()
    const api = engine.univerAPI
    const injector = (api as unknown as { _injector: Injector })._injector
    controller = new ScriptsController(api, injector, () => vmWorker())
    api.disposeUnit('parity')
    setProvenance('mine', 'new')
    api.createWorkbook({ id: 'mine', sheetOrder: ['s'], sheets: { s: { id: 's', name: 'S' } } })
    controller.create('Functions', FUNCTION_SOURCE)
    const state = await controller.loadFunctions(true)
    expect(state.functions.map((f) => f.name)).toEqual(['DOUBLE'])
    expect(await cellAfterCalculation(api, '=DOUBLE(2)')).toBe(4)
  })
})
