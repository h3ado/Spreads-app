import type { Injector } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { checkSource, codeOnly } from '../../src/scripts/sandbox'
import { ScriptRunner } from '../../src/scripts/runner'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { vmWorker, type VmWorker } from './helpers'

let engine: HeadlessEngine | null = null
afterEach(() => {
  engine?.dispose()
  engine = null
})

/** Stand-ins for the browser's network and storage APIs, which the sandbox must remove. */
const browserGlobals = () => ({
  fetch: () => Promise.resolve('fetched'),
  XMLHttpRequest: class { open() {} send() {} },
  WebSocket: class {},
  EventSource: class {},
  importScripts: () => 'imported',
  indexedDB: { open: () => 'opened' },
  caches: { open: () => 'opened' },
  BroadcastChannel: class {},
})

function setup() {
  engine = createHeadlessEngine({ workbook: { id: 'wb', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1' } } } })
  const workers: VmWorker[] = []
  const runner = new ScriptRunner(engine.univerAPI, () => {
    const worker = vmWorker(browserGlobals())
    workers.push(worker)
    return worker
  }, (engine.univerAPI as unknown as { _injector: Injector })._injector)
  const run = async (source: string, options: { allowNetwork?: boolean; timeoutMs?: number } = {}) => {
    const output: string[] = []
    const handle = runner.run({ unitId: 'wb', name: 'Probe', source, onConsole: (_l, text) => output.push(text), ...options })
    return { handle, output, workers }
  }
  return { run, runner, workers }
}

const probe = (expr: string) => `try { const r = await (${expr}); console.log('allowed', String(r)) } catch (e) { console.log('blocked', e.message) }`

describe('script sandbox', () => {
  const blockedApis = [
    'fetch("https://example.com")',
    'new XMLHttpRequest()',
    'new WebSocket("wss://example.com")',
    'new EventSource("/x")',
    'importScripts("https://example.com/x.js")',
    'indexedDB.open("x")',
    'caches.open("x")',
    'new BroadcastChannel("x")',
    'Object.getPrototypeOf(globalThis).fetch("https://example.com")',
    'eval("1 + 1")',
    'Function("return 1")()',
    '(function () {}).constructor("return 1")()',
    '(async function () {}).constructor("return 1")()',
    'setTimeout("console.log(1)", 0)',
  ]
  for (const api of blockedApis) {
    it(`blocks ${api}`, async () => {
      const { run } = setup()
      const { handle, output } = await run(probe(api))
      const outcome = await handle.done
      expect(outcome.ok).toBe(true)
      expect(output[0]).toMatch(/^blocked /)
    })
  }

  it('leaves fetch available when the workbook allows network', async () => {
    const { run } = setup()
    const { handle, output } = await run(probe('fetch("https://example.com")'), { allowNetwork: true })
    await handle.done
    expect(output).toEqual(['allowed fetched'])
  })

  it('still blocks storage and code loading when network is allowed', async () => {
    const { run } = setup()
    const { handle, output } = await run(`${probe('indexedDB.open("x")')}\n${probe('eval("1")')}`, { allowNetwork: true })
    await handle.done
    expect(output.every((line) => line.startsWith('blocked'))).toBe(true)
  })

  it('refuses dynamic import() before running anything', async () => {
    const { run } = setup()
    const { handle, output } = await run('console.log("ran")\nconst m = await import("https://example.com/x.js")')
    const outcome = await handle.done
    expect(output).toEqual([])
    expect(outcome.ok).toBe(false)
    if (!outcome.ok) {
      expect(outcome.error.message).toMatch(/import\(\) is not available/)
      expect(outcome.error.line).toBe(2)
    }
  })

  it('stops a script that runs past its time limit and terminates the worker', async () => {
    const { run } = setup()
    const { handle, workers } = await run('while (true) await new Promise((r) => setTimeout(r, 5))', { timeoutMs: 150 })
    const outcome = await handle.done
    expect(outcome.ok).toBe(false)
    if (!outcome.ok) expect(outcome.timedOut).toBe(true)
    expect(workers[0].terminated).toBe(true)
  })

  it('stops a running script on request', async () => {
    const { run, runner } = setup()
    const { handle, workers } = await run('while (true) await new Promise((r) => setTimeout(r, 5))')
    expect(runner.running).toBe(true)
    setTimeout(() => handle.stop(), 30)
    const outcome = await handle.done
    expect(outcome).toMatchObject({ ok: false, stopped: true })
    expect(workers[0].terminated).toBe(true)
    expect(runner.running).toBe(false)
  })

  it('refuses a second run while one is running', async () => {
    const { run } = setup()
    const first = await run('await new Promise((r) => setTimeout(r, 50))')
    const second = await run('1')
    const outcome = await second.handle.done
    expect(outcome.ok).toBe(false)
    await first.handle.done
  })
})

describe('source checks', () => {
  it('ignores import( in comments, strings and templates', () => {
    expect(checkSource('// import("x")\nconst s = "import(x)"\nconst t = `import(${1})`\n/* import(y) */')).toBeNull()
  })
  it('finds import() in code, including inside template substitutions', () => {
    expect(checkSource('const x = `${await import("y")}`')?.message).toMatch(/import\(\)/)
    expect(checkSource('a\n  b; import ("x")')).toMatchObject({ line: 2 })
  })
  it('does not mistake a method named import for dynamic import', () => {
    expect(checkSource('loader.import("x")')).toBeNull()
  })
  it('refuses module syntax', () => {
    expect(checkSource('import x from "y"')?.message).toMatch(/not modules/)
  })
  it('keeps line breaks when blanking', () => {
    expect(codeOnly('a // c\nb "s"').split('\n').length).toBe(2)
  })
})
