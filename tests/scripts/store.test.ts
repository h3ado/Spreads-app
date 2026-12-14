import type { Injector } from '@univerjs/presets'
import { IUniverInstanceService } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { sandboxCsp } from '../../server/sandbox-csp.mjs'
import { decodeFile, encodeFile } from '../../src/io/index'
import { readScripts, SCRIPTS_RESOURCE, uniqueName, validScriptName } from '../../src/scripts/model'
import { ScriptsStore } from '../../src/scripts/store'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

let engine: HeadlessEngine | null = null
afterEach(() => {
  engine?.dispose()
  engine = null
})

describe('scripts store', () => {
  it('keeps scripts in the workbook resource, undoably, and round-trips them through a .sheet file', async () => {
    engine = createHeadlessEngine({ workbook: { id: 'wb', sheetOrder: ['s'], sheets: { s: { id: 's', name: 'S' } } } })
    const api = engine.univerAPI
    const injector = (api as unknown as { _injector: Injector })._injector
    const store = new ScriptsStore(injector)
    // The store was created after the workbook: it starts empty.
    expect(store.get('wb').scripts).toEqual([])
    // A capability flag in the data (as an old or hostile file would carry it) is never kept.
    expect(store.set('wb', { version: 1, scripts: [{ id: 'a', name: 'First', language: 'javascript', source: '1' }], allowNetwork: true } as never)).toBe(true)
    expect(store.get('wb')).not.toHaveProperty('allowNetwork')
    expect(store.set('wb', store.get('wb'))).toBe(false)
    injector.get(IUniverInstanceService).focusUnit('wb')
    await api.undo()
    expect(store.get('wb').scripts).toEqual([])
    await api.redo()
    expect(store.get('wb').scripts.map((s) => s.name)).toEqual(['First'])

    const snapshot = api.getActiveWorkbook()!.save()
    expect(snapshot.resources?.find((r) => r.name === SCRIPTS_RESOURCE)?.data).toContain('"First"')
    const bytes = await encodeFile('sheet', snapshot)
    const reopened = await decodeFile('again.sheet', bytes)
    api.disposeUnit('wb')
    api.createWorkbook({ ...reopened, id: 'wb2' })
    expect(store.get('wb2')).toMatchObject({ scripts: [{ name: 'First', source: '1' }] })
    expect(store.get('wb2')).not.toHaveProperty('allowNetwork')
    store.dispose()
  })

  it('reads damaged or foreign data without throwing', () => {
    expect(readScripts(null)).toEqual({ version: 1, scripts: [] })
    expect(readScripts({ scripts: [{ name: 'x' }, 5, { name: 'ok', source: 's', id: 'i' }, { name: 'dup', source: 's', id: 'i' }] }).scripts.map((s) => s.name)).toEqual(['ok', 'dup'])
    const ids = readScripts({ scripts: [{ name: 'a', source: '', id: 'i' }, { name: 'b', source: '', id: 'i' }] }).scripts.map((s) => s.id)
    expect(new Set(ids).size).toBe(2)
  })

  it('checks names as button macros need them', () => {
    expect(validScriptName('My_Macro2')).toBeNull()
    expect(validScriptName('2fast')).toMatch(/letter/)
    expect(validScriptName('has space')).toMatch(/letter/)
    expect(uniqueName('Script1', ['Script1', 'script2'])).toBe('Script3')
  })
})

describe('sandbox Content-Security-Policy', () => {
  it('is sent only for the sandbox worker, without connections unless asked', () => {
    expect(sandboxCsp('/assets/index-abc.js')).toBeNull()
    expect(sandboxCsp('/assets/script-sandbox.worker-abc.js')).toBe("default-src 'none'; script-src 'self' 'unsafe-eval'; connect-src 'none'")
    expect(sandboxCsp('/src/scripts/script-sandbox.worker.ts?worker_file&type=module&network=1')).toContain('connect-src *')
  })
})
