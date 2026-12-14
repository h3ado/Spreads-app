import { afterEach, describe, expect, it } from 'vitest'
import type { PluginManager } from '../../src/plugins/manager'
import { setProvenance, resetProvenance } from '../../src/security/provenance'
import type { HeadlessEngine } from '../parity/engine'
import { engineWith, exampleText, managerOn, rawManifest } from './helpers'

let engine: HeadlessEngine | null = null
let manager: PluginManager | null = null
afterEach(() => {
  manager?.dispose()
  manager = null
  engine?.dispose()
  engine = null
  resetProvenance()
})

async function setup(values: Record<string, string | number> = {}) {
  setProvenance('wb', 'new')
  engine = engineWith(values)
  const made = managerOn(engine)
  manager = made.manager
  return { engine, ...made }
}

async function installText(m: PluginManager, text: string, scope: 'user' | 'workbook' = 'user') {
  const prepared = await m.prepare(text)
  if (!prepared.ok) throw new Error(prepared.errors.join('\n'))
  return m.install(prepared.manifest, scope)
}

describe('plugin functions', () => {
  it('registers the example plugin\'s functions with its prefix and calculates them', async () => {
    const { engine: e, manager: m } = await setup({ A1: 'The quick brown fox', A2: 'jumps' })
    expect(await installText(m, exampleText())).toBeNull()
    const entry = m.entries()[0]
    expect(entry).toMatchObject({ status: 'running', functions: ['TEXTTOOLS.SLUG', 'TEXTTOOLS.WORDCOUNT'], clashes: [] })
    expect(await e.evaluate('=TEXTTOOLS.WORDCOUNT(A1)')).toBe(4)
    expect(await e.evaluate('=TEXTTOOLS.WORDCOUNT(A1:A2)')).toBe(5)
    expect(await e.evaluate('=TEXTTOOLS.SLUG("Héllo, World!")')).toBe('hello-world')
    // Without the prefix it is not a function.
    expect(await e.evaluate('=WORDCOUNT(A1)')).toBe('#NAME?')
  })

  it('refuses a function name a built-in already has', async () => {
    const { engine: e, manager: m } = await setup()
    // Plugin id ...norm gives the prefix NORM: NORM.DIST is Excel's.
    const text = JSON.stringify(rawManifest({
      id: 'com.example.norm',
      contributes: { functions: [{ name: 'DIST' }, { name: 'TWICE' }] },
      source: "plugin.registerFunction('DIST', () => 'hijacked')\nplugin.registerFunction('TWICE', (x) => x * 2)",
    }))
    expect(await installText(m, text)).toBeNull()
    const entry = m.entries()[0]
    expect(entry.clashes).toEqual(['NORM.DIST'])
    expect(entry.functions).toEqual(['NORM.TWICE'])
    expect(await e.evaluate('=NORM.TWICE(21)')).toBe(42)
    expect(await e.evaluate('=ROUND(NORM.DIST(0,0,1,TRUE),2)')).toBe(0.5)
  })

  it('refuses a name another plugin already registered', async () => {
    const { engine: e, manager: m } = await setup()
    const plugin = (id: string, value: string) => JSON.stringify(rawManifest({ id, name: id.split('.')[1], contributes: { functions: [{ name: 'WHO' }] }, source: `plugin.registerFunction('WHO', () => '${value}')` }))
    expect(await installText(m, plugin('com.first.tools', 'first'))).toBeNull()
    expect(await installText(m, plugin('org.second.tools', 'second'))).toBeNull()
    const [first, second] = m.entries()
    expect(first.functions).toEqual(['TOOLS.WHO'])
    expect(second.clashes).toEqual(['TOOLS.WHO'])
    expect(await e.evaluate('=TOOLS.WHO()')).toBe('first')
  })

  it('refuses to register a function the manifest does not declare', async () => {
    const { manager: m } = await setup()
    const text = JSON.stringify(rawManifest({ contributes: { functions: [{ name: 'OK' }] }, source: "plugin.registerFunction('OK', () => 1)\nplugin.registerFunction('SUM', () => 2)" }))
    expect(await installText(m, text)).toBeNull()
    expect(m.entries()[0]).toMatchObject({ status: 'stopped' })
    expect(m.entries()[0].error).toMatch(/SUM is not a function this plugin declares/)
  })

  it('takes functions away when the plugin is turned off or removed (#NAME?)', async () => {
    const { engine: e, manager: m } = await setup({ A1: 'one two' })
    await installText(m, exampleText())
    expect(await e.evaluate('=TEXTTOOLS.WORDCOUNT(A1)')).toBe(2)
    await m.setEnabled('user:com.example.texttools', false)
    expect(m.entries()[0].status).toBe('disabled')
    expect(await e.evaluate('=TEXTTOOLS.WORDCOUNT(A1)')).toBe('#NAME?')
    await m.setEnabled('user:com.example.texttools', true)
    expect(await e.evaluate('=TEXTTOOLS.WORDCOUNT(A1)')).toBe(2)
    await m.remove('user:com.example.texttools')
    expect(m.entries()).toEqual([])
    expect(await e.evaluate('=TEXTTOOLS.WORDCOUNT(A1)')).toBe('#NAME?')
  })

  it('runs the Title Case command on the selection as one step, and its panel', async () => {
    const { engine: e, manager: m } = await setup({ A1: 'the QUICK brown-fox', A2: 'already Done' })
    await installText(m, exampleText())
    const sheet = e.univerAPI.getActiveWorkbook()!.getActiveSheet()
    sheet.getRange('A1:A2').activate()
    expect(await m.runCommand('user:com.example.texttools', 'titleCase')).toBe(true)
    expect(e.getRange('A1:A2')).toEqual([['The Quick Brown-Fox'], ['Already Done']])
    expect(await m.openPanel('user:com.example.texttools', 'wordcount')).toBe(true)
    const body = m.panel?.ui?.body ?? []
    expect(body[1]).toMatchObject({ type: 'text', text: expect.stringMatching(/A1:A2: 5 words in 2 cell/) })
    await m.panelEvent({ type: 'change', id: 'unit', value: 'characters', values: { unit: 'characters' } })
    expect(m.panel?.ui?.body[1]).toMatchObject({ type: 'text', text: expect.stringMatching(/31 characters/) })
  })
})
