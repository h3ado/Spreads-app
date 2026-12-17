// The packed desktop app's contents (scripts/desktop-stage.mjs, package.json `build`) and the key
// check of the packed app (scripts/ai-check-dist.mjs --packed). The packed app itself is checked by
// scripts/packed-deps-check.mjs and scripts/packed-smoke.mjs.
import { existsSync, mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, relative } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import { checkPacked } from '../../scripts/ai-check-dist.mjs'
import { dependencyClosure, RUNTIME_DEPENDENCIES, SERVER_EXCLUDES } from '../../scripts/desktop-stage.mjs'

const pkg = JSON.parse(readFileSync('package.json', 'utf8'))

function walk(dir: string): string[] {
  return readdirSync(dir).flatMap((name) => {
    const path = join(dir, name)
    return statSync(path).isDirectory() ? walk(path) : [path]
  })
}

const excluded = (file: string) => {
  const rel = relative('server', file).split('\\').join('/')
  return SERVER_EXCLUDES.some((ex: string) => rel === ex || rel.startsWith(`${ex}/`))
}
const packedServerFiles = () => walk('server').filter((f) => f.endsWith('.mjs') && !excluded(f))

describe('desktop package contents', () => {
  it('lists exactly the packages the packed server imports by name', () => {
    const names = new Set<string>()
    for (const file of packedServerFiles()) {
      const code = readFileSync(file, 'utf8').replace(/\/\*[\s\S]*?\*\//g, '')
      for (const m of code.matchAll(/(?:\bfrom\s+|\bimport\(\s*)['"]([^'"./][^'"]*)['"]/g)) {
        if (m[1].startsWith('node:')) continue
        names.add(m[1].startsWith('@') ? m[1].split('/').slice(0, 2).join('/') : m[1].split('/')[0])
      }
      // `const name = 'pg'; import(name)`: loaded on first use.
      if (/const name = 'pg'/.test(code)) names.add('pg')
    }
    expect([...names].sort()).toEqual([...RUNTIME_DEPENDENCIES].sort())
  })

  it('leaves out only files that exist, and nothing the packed server imports', () => {
    for (const ex of SERVER_EXCLUDES) expect(existsSync(join('server', ex)), ex).toBe(true)
    for (const file of packedServerFiles()) {
      const code = readFileSync(file, 'utf8').replace(/\/\*[\s\S]*?\*\//g, '')
      for (const m of code.matchAll(/(?:\bfrom\s+|\bimport\(\s*)['"](\.{1,2}\/[^'"]+)['"]/g)) {
        const target = join(file, '..', m[1])
        // The one development-only import: the fake SEC company behind `dev: true` (server/edgar/proxy.mjs).
        if (file.endsWith(join('edgar', 'proxy.mjs')) && m[1] === './fake.mjs') continue
        expect(excluded(target), `${file} imports ${m[1]}`).toBe(false)
      }
    }
  })

  it('copies the runtime packages with what they depend on', () => {
    const names = dependencyClosure().map((p: { name: string }) => p.name)
    for (const name of [...RUNTIME_DEPENDENCIES, 'pg-pool', 'pg-protocol']) expect(names).toContain(name)
    for (const name of ['electron', 'vite', 'react', '@univerjs/presets', '@duckdb/duckdb-wasm']) expect(names).not.toContain(name)
  })

  it('packs an ad-hoc signed asar app from the staged folder, without downloads', () => {
    const b = pkg.build
    expect(b.directories.app).toBe('.desktop-stage')
    expect(b.asar).toBe(true)
    expect(b.asarUnpack).toEqual(expect.arrayContaining(['**/*.wasm', 'dist/duckdb-extensions/**', '**/*.node']))
    expect(b.electronLanguages).toEqual(['en'])
    expect(b.electronDist).toBe('node_modules/electron/dist')
    expect(b.mac.identity).toBe('-')
    expect(b.mac.hardenedRuntime).toBe(false)
    expect(b.mac.notarize).toBe(false)
    // electron-builder's own zip/dmg targets download 7-Zip and dmgbuild; scripts/desktop-pack.mjs uses ditto and hdiutil.
    expect(b.mac.target).toEqual([{ target: 'dir', arch: ['arm64'] }])
    expect(b.productName).toBe('Spreads')
    expect(b.appId).toBe('local.spreadsheet.desktop')
  })
})

describe('key check of the packed app', () => {
  let dir = ''
  afterEach(() => {
    if (dir) rmSync(dir, { recursive: true, force: true })
  })
  const fakeApp = (asar: string, extra: Record<string, string> = {}) => {
    dir = mkdtempSync(join(tmpdir(), 'packed-key-'))
    const resources = join(dir, 'Spreads.app', 'Contents', 'Resources')
    mkdirSync(join(resources, 'app.asar.unpacked'), { recursive: true })
    writeFileSync(join(resources, 'app.asar'), asar)
    for (const [name, text] of Object.entries(extra)) writeFileSync(join(resources, 'app.asar.unpacked', name), text)
    return join(dir, 'Spreads.app')
  }

  it('passes the server code that names the key pattern', () => {
    const result = checkPacked(fakeApp(`{"files":{"server":{}}}text.replace(/sk-ant-[A-Za-z0-9_-]{8,}/g, '[redacted]')`))
    expect(result.problems).toEqual([])
    expect(result.ok).toBe(true)
  })

  it('fails on a key, a configured value and an .env file', () => {
    const key = `sk-ant-api03-${'x'.repeat(40)}`
    expect(checkPacked(fakeApp(`const k = "${key}"`)).ok).toBe(false)
    expect(checkPacked(fakeApp('{"files":{".env.local":{"size":3}}}')).problems).toEqual(['app.asar holds an .env file'])
    expect(checkPacked(fakeApp('clean', { 'notes.txt': 'my-configured-secret-value' }), ['my-configured-secret-value']).ok).toBe(false)
    expect(checkPacked(fakeApp('clean', { '.env': 'A=1' })).problems).toEqual(['app.asar.unpacked/.env is an .env file'])
  })
})
