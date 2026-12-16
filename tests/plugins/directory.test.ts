import { generateKeyPairSync, sign } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { afterEach, describe, expect, it } from 'vitest'
import { buildDirectory, directoryIndex, packagePath, textToolsManifest } from '../../examples/plugins/build.mjs'
import {
  checkPackageBytes, directoryState, type DirectoryEntry, fetchDirectoryPackage, filterEntries, manifestMatchesEntry, sha256Hex, validateDirectoryIndex,
} from '../../src/plugins/directory/directory'
import BUNDLED from '../../src/plugins/directory/index.json'
import { canonicalJson, ed25519Supported, keyIdOf, SIGNATURE_CONTEXT, signedBytes, verifyPackageSignature } from '../../src/plugins/directory/signature'
import { TRUSTED_PUBLISHERS, trustedPublishers } from '../../src/plugins/directory/trusted-keys'
import { compareVersions, parseManifestText } from '../../src/plugins/manifest'
import { planInstall } from '../../src/plugins/permissions'
import { memoryPluginStore } from '../../src/plugins/user-store'
import { engineWith, evaluateActive, exampleText, managerOn } from './helpers'

const PUBLIC = new URL('../../public/plugins/', import.meta.url)
const packageText = (id: string) => readFileSync(new URL(`${id}.saplugin.json`, PUBLIC), 'utf8')
const BASE = 'https://sheet.test/'

function index(): DirectoryEntry[] {
  const result = validateDirectoryIndex(BUNDLED)
  if (!result.ok) throw new Error(result.errors.join('\n'))
  return result.index.plugins
}

/** A fetch that serves the public/ packages for this origin only. */
const servePublic = (tamper?: (text: string) => string): typeof fetch => (async (input: RequestInfo | URL) => {
  const url = new URL(String(input))
  if (url.origin !== new URL(BASE).origin) throw new Error(`fetch to another origin: ${url.href}`)
  const id = /^\/plugins\/(.+)\.saplugin\.json$/.exec(url.pathname)?.[1]
  if (!id) return new Response('missing', { status: 404 })
  const text = packageText(id)
  return new Response(tamper ? tamper(text) : text, { status: 200 })
}) as typeof fetch

describe('the bundled plugin directory', () => {
  it('is valid, lists six first-party plugins, and matches the packages served byte for byte', async () => {
    const entries = index()
    expect(entries.map((e) => e.id)).toEqual([
      'com.spreadsheetapp.unitconvert', 'com.spreadsheetapp.datacleaner', 'com.spreadsheetapp.randomsample',
      'com.spreadsheetapp.loancalc', 'com.spreadsheetapp.colorlegend', 'com.spreadsheetapp.jsontable',
    ])
    for (const entry of entries) {
      const bytes = readFileSync(new URL(`${entry.id}.saplugin.json`, PUBLIC))
      expect(entry.author).toBe('Spreadsheet App examples')
      expect(entry.size, entry.id).toBe(bytes.byteLength)
      expect(await sha256Hex(new Uint8Array(bytes)), entry.id).toBe(entry.sha256)
      const parsed = parseManifestText(bytes.toString('utf8'))
      expect(parsed.ok, entry.id).toBe(true)
      if (parsed.ok) expect(manifestMatchesEntry(parsed.manifest, entry)).toBeNull()
      // No example asks for the network.
      expect(entry.permissions).not.toContain('network')
    }
  })

  it('is what `node examples/plugins/build.mjs` writes from the sources', () => {
    const packages = buildDirectory()
    for (const { manifest, text } of packages) expect(packageText(manifest.id), manifest.id).toBe(text)
    expect(directoryIndex(packages)).toEqual(BUNDLED)
    expect(packages.every(({ manifest }) => manifest.contributes && packagePath(manifest.id) === `plugins/${manifest.id}.saplugin.json`)).toBe(true)
    // The file example is unchanged.
    expect(JSON.parse(exampleText())).toEqual(textToolsManifest(readFileSync(new URL('../../examples/plugins/text-tools.js', import.meta.url), 'utf8')))
  })

  it('ships no trusted publisher keys', () => {
    expect(TRUSTED_PUBLISHERS).toEqual([])
    expect(trustedPublishers()).toEqual([])
  })
})

describe('directory index validation', () => {
  const good = () => JSON.parse(JSON.stringify(BUNDLED)) as { plugins: Array<Record<string, unknown>> } & Record<string, unknown>
  const errorsFor = (mutate: (index: ReturnType<typeof good>) => void) => {
    const value = good()
    mutate(value)
    const result = validateDirectoryIndex(value)
    return result.ok ? [] : result.errors
  }

  it('refuses other formats, versions and shapes', () => {
    expect(validateDirectoryIndex(null).ok).toBe(false)
    expect(validateDirectoryIndex([]).ok).toBe(false)
    expect(errorsFor((i) => { i.format = 'something' })[0]).toMatch(/Not a plugin directory index/)
    expect(errorsFor((i) => { i.formatVersion = 2 })[0]).toMatch(/version 2 is not supported/)
    expect(errorsFor((i) => { i.plugins = {} as never })[0]).toMatch(/must be a list/)
  })

  it('refuses entries that could point elsewhere or lie about their contents', () => {
    expect(errorsFor((i) => { i.plugins[0].package = 'https://evil.test/x.saplugin.json' })[0]).toMatch(/package/)
    expect(errorsFor((i) => { i.plugins[0].package = 'plugins/com.spreadsheetapp.loancalc.saplugin.json' })[0]).toMatch(/package/)
    expect(errorsFor((i) => { i.plugins[0].package = '../api/x' })[0]).toMatch(/package/)
    expect(errorsFor((i) => { i.plugins[0].sha256 = 'abc' })[0]).toMatch(/sha256/)
    expect(errorsFor((i) => { i.plugins[0].size = 0 })[0]).toMatch(/size/)
    expect(errorsFor((i) => { i.plugins[0].size = 5 * 1024 * 1024 })[0]).toMatch(/size/)
    expect(errorsFor((i) => { i.plugins[0].permissions = ['root'] })[0]).toMatch(/permissions/)
    expect(errorsFor((i) => { i.plugins[0].permissions = ['ui', 'ui'] })[0]).toMatch(/listed twice/)
    expect(errorsFor((i) => { i.plugins[0].version = 'one' })[0]).toMatch(/version/)
    expect(errorsFor((i) => { i.plugins[0].category = 'Games' })[0]).toMatch(/category/)
    expect(errorsFor((i) => { i.plugins[0].name = '<b>x</b>' })[0]).toMatch(/name/)
    expect(errorsFor((i) => { i.plugins[0].description = 'a‮b' })[0]).toMatch(/description/)
    expect(errorsFor((i) => { i.plugins[1].id = i.plugins[0].id; i.plugins[1].package = i.plugins[0].package })[0]).toMatch(/listed twice/)
    expect(errorsFor((i) => { i.plugins[0].id = 'Not.An.Id' })[0]).toMatch(/reverse-DNS/)
  })

  it('keeps only known fields', () => {
    const value = good()
    value.plugins[0].homepage = 'https://example.com'
    const result = validateDirectoryIndex(value)
    expect(result.ok).toBe(true)
    if (result.ok) expect(Object.keys(result.index.plugins[0])).not.toContain('homepage')
  })
})

describe('installing from the directory', () => {
  it('refuses a package whose SHA-256 or size does not match the index, before reading it', async () => {
    const entry = index().find((e) => e.id === 'com.spreadsheetapp.jsontable')!
    const text = packageText(entry.id)
    const bytes = new TextEncoder().encode(text)
    expect(await checkPackageBytes(entry, bytes)).toEqual({ ok: true, text })
    // Same size, one character changed.
    const changed = new TextEncoder().encode(text.replace('Paste JSON', 'Paste JS0N'))
    expect(changed.byteLength).toBe(entry.size)
    expect(await checkPackageBytes(entry, changed)).toMatchObject({ ok: false, error: expect.stringMatching(/does not match the directory's checksum \(SHA-256\)/) })
    expect(await checkPackageBytes(entry, bytes.slice(1))).toMatchObject({ ok: false, error: expect.stringMatching(/bytes; the directory says/) })
    expect(await checkPackageBytes({ ...entry, size: 2, sha256: await sha256Hex(new Uint8Array([0xff, 0xfe])) }, new Uint8Array([0xff, 0xfe]))).toMatchObject({ ok: false, error: expect.stringMatching(/not UTF-8/) })
  })

  it('fetches only from the app\'s own origin', async () => {
    const entry = index()[0]
    const calls: string[] = []
    const spy = (async (input: RequestInfo | URL) => {
      calls.push(String(input))
      return servePublic()(input)
    }) as typeof fetch
    expect(await fetchDirectoryPackage(entry, spy, BASE)).toMatchObject({ ok: true })
    expect(calls).toEqual([`${BASE}${entry.package}`])
    expect(await fetchDirectoryPackage({ ...entry, package: 'https://evil.test/x' }, spy, BASE)).toEqual({ ok: false, error: 'Directory packages come only from this app.' })
    expect(await fetchDirectoryPackage({ ...entry, package: `${entry.package}?x=1` }, spy, BASE)).toEqual({ ok: false, error: 'Directory packages come only from this app.' })
    expect(calls).toHaveLength(1)
    const failing = (async () => {
      throw new TypeError('Failed to fetch')
    }) as typeof fetch
    expect(await fetchDirectoryPackage(entry, failing, BASE)).toMatchObject({ ok: false, error: expect.stringMatching(/could not be loaded/) })
  })

  it('the manager installs a directory plugin only when the package matches, and records where it came from', async () => {
    const engine = engineWith()
    const { manager } = managerOn(engine)
    try {
      const refused = await manager.prepareFromDirectory('com.spreadsheetapp.loancalc', servePublic((t) => t.replace('Loan payment', 'Loan paymenT')), BASE)
      expect(refused).toMatchObject({ ok: false, errors: [expect.stringMatching(/checksum/)] })
      expect(manager.entries()).toEqual([])
      const prepared = await manager.prepareFromDirectory('com.spreadsheetapp.loancalc', servePublic(), BASE)
      expect(prepared.ok).toBe(true)
      if (!prepared.ok) return
      expect(prepared.origin).toEqual({ kind: 'directory' })
      expect(prepared.plans.user).toMatchObject({ kind: 'new', needsConsent: true })
      expect(await manager.install(prepared.manifest, 'user', { origin: prepared.origin })).toBeNull()
      expect(manager.entries()[0]).toMatchObject({ manifest: { id: 'com.spreadsheetapp.loancalc', version: '1.1.0' }, origin: { kind: 'directory' }, status: 'running' })
      expect(manager.entries()[0].functions).toEqual(['LOANCALC.PAYMENT', 'LOANCALC.TOTALINTEREST', 'LOANCALC.BALANCE'])
      expect(await manager.prepareFromDirectory('com.example.nope', servePublic(), BASE)).toMatchObject({ ok: false })
    } finally {
      manager.dispose()
      engine.dispose()
    }
  })

  it('every directory plugin starts in the sandbox and its functions calculate', async () => {
    const engine = engineWith()
    const { manager } = managerOn(engine)
    try {
      for (const entry of index()) {
        const prepared = await manager.prepareFromDirectory(entry.id, servePublic(), BASE)
        if (!prepared.ok) throw new Error(prepared.errors.join(' '))
        expect(await manager.install(prepared.manifest, 'user', { origin: prepared.origin }), entry.id).toBeNull()
      }
      expect(manager.entries().map((e) => `${e.manifest.id}:${e.status}:${e.error ?? ''}`)).toEqual(index().map((e) => `${e.id}:running:`))
      expect(await evaluateActive(engine, '=UNITCONVERT.CONVERT(1,"mi","km")')).toBe(1.609344)
      expect(await evaluateActive(engine, '=UNITCONVERT.CONVERT(0,"C","K")')).toBe(273.15)
      expect(await evaluateActive(engine, '=DATACLEANER.CLEAN("  a\u00A0  b ")')).toBe('a b')
      expect(await evaluateActive(engine, '=DATACLEANER.CLEAN("hello. world","sentence")')).toBe('Hello. World')
      expect(await evaluateActive(engine, '=LOANCALC.PAYMENT(250000,0.05,25)')).toBe(1461.48)
      expect(await evaluateActive(engine, '=LOANCALC.BALANCE(1200,0,1,6)')).toBe(600)
      expect(await evaluateActive(engine, '=JSONTABLE.GET("{""a"":{""b"":[5,6]}}","a.b[1]")')).toBe(6)
      expect(typeof await evaluateActive(engine, '=RANDOMSAMPLE.SEEDED(1)')).toBe('number')
    } finally {
      manager.dispose()
      engine.dispose()
    }
  })

  it('keeps the origin in the user store', async () => {
    const store = memoryPluginStore()
    const parsed = parseManifestText(packageText('com.spreadsheetapp.datacleaner'))
    if (!parsed.ok) throw new Error('bad package')
    await store.put({ manifest: parsed.manifest, enabled: true, installedAt: 1, origin: { kind: 'signed', publisher: 'Example Ltd' } })
    expect((await store.list())[0].origin).toEqual({ kind: 'signed', publisher: 'Example Ltd' })
    await store.put({ manifest: parsed.manifest, enabled: true, installedAt: 1, origin: { kind: 'signed', publisher: '<script>' } as never })
    expect((await store.list())[0].origin).toBeUndefined()
  })
})

describe('updates and versions', () => {
  it('compares versions as semver', () => {
    expect(compareVersions('1.1.0', '1.0.9')).toBeGreaterThan(0)
    expect(compareVersions('1.10.0', '1.9.0')).toBeGreaterThan(0)
    expect(compareVersions('2.0.0-beta.2', '2.0.0-beta.10')).toBeLessThan(0)
    expect(compareVersions('2.0.0', '2.0.0-rc.1')).toBeGreaterThan(0)
    expect(compareVersions('1.0.0', '1.0.0')).toBe(0)
  })

  it('offers Install, Installed, Update (with the permissions it adds) or nothing for a newer copy', () => {
    const entry = { version: '1.1.0', permissions: ['write-workbook', 'ui'] as const }
    expect(directoryState({ ...entry, permissions: [...entry.permissions] }, null)).toEqual({ kind: 'available' })
    expect(directoryState({ ...entry, permissions: [...entry.permissions] }, { version: '1.1.0', permissions: ['write-workbook', 'ui'] })).toEqual({ kind: 'installed', version: '1.1.0' })
    expect(directoryState({ ...entry, permissions: [...entry.permissions] }, { version: '1.0.0', permissions: ['ui'] })).toEqual({ kind: 'update', from: '1.0.0', to: '1.1.0', addedPermissions: ['write-workbook'] })
    expect(directoryState({ ...entry, permissions: [...entry.permissions] }, { version: '1.0.0', permissions: ['write-workbook', 'ui'] })).toEqual({ kind: 'update', from: '1.0.0', to: '1.1.0', addedPermissions: [] })
    expect(directoryState({ ...entry, permissions: [...entry.permissions] }, { version: '2.0.0', permissions: [] })).toEqual({ kind: 'newer', version: '2.0.0' })
  })

  it('asks for consent again when an update adds permissions', () => {
    const v1 = { version: '1.0.0', permissions: ['ui' as const], source: 'a' }
    const v2 = { version: '1.1.0', permissions: ['write-workbook' as const, 'ui' as const], source: 'b' }
    expect(planInstall(v1, v2)).toEqual({ kind: 'update', from: '1.0.0', added: ['write-workbook'], removed: [], needsConsent: true })
    expect(planInstall(v2, { ...v2, version: '1.2.0' })).toMatchObject({ kind: 'update', added: [], needsConsent: false })
    expect(planInstall(v2, v1)).toMatchObject({ kind: 'downgrade' })
  })

  it('searches and filters by category', () => {
    const entries = index()
    expect(filterEntries(entries, 'json', 'All').map((e) => e.id)).toEqual(['com.spreadsheetapp.jsontable'])
    expect(filterEntries(entries, 'PAYMENT', 'All').map((e) => e.id)).toEqual(['com.spreadsheetapp.loancalc'])
    expect(filterEntries(entries, '', 'Data').map((e) => e.id)).toEqual(['com.spreadsheetapp.datacleaner', 'com.spreadsheetapp.randomsample', 'com.spreadsheetapp.jsontable'])
    expect(filterEntries(entries, 'nothing like this', 'All')).toEqual([])
  })
})

describe('signed plugin files', () => {
  const pkg = () => JSON.parse(packageText('com.spreadsheetapp.datacleaner')) as Record<string, unknown>
  const keys = () => {
    const { publicKey, privateKey } = generateKeyPairSync('ed25519')
    const raw = Buffer.from(publicKey.export({ format: 'jwk' }).x!, 'base64url')
    return { raw, privateKey }
  }
  const signPkg = async (value: Record<string, unknown>, key: ReturnType<typeof keys>) => ({
    ...value,
    signature: { alg: 'Ed25519', keyId: await keyIdOf(new Uint8Array(key.raw)), value: sign(null, Buffer.from(SIGNATURE_CONTEXT + canonicalJson(value)), key.privateKey).toString('base64') },
  })

  it('canonical JSON sorts keys at every level and ignores formatting', () => {
    expect(canonicalJson({ b: 1, a: { d: [3, { y: 1, x: 2 }], c: 'é' } })).toBe('{"a":{"c":"é","d":[3,{"x":2,"y":1}]},"b":1}')
    const a = signedBytes({ x: 1, signature: { anything: true }, y: [1, 2] })
    const b = signedBytes({ y: [1, 2], x: 1 })
    expect(Buffer.from(a).equals(Buffer.from(b))).toBe(true)
  })

  it('this Node has WebCrypto Ed25519 (the tests below need it)', async () => {
    expect(await ed25519Supported()).toBe(true)
  })

  it('verifies a signature from a trusted publisher', async () => {
    const key = keys()
    const signed = await signPkg(pkg(), key)
    expect(await verifyPackageSignature(signed, [{ name: 'Example Ltd', publicKey: key.raw.toString('base64') }])).toEqual({ status: 'verified', publisher: 'Example Ltd' })
    // Formatting of the file does not matter; the signature covers the content.
    const reformatted = JSON.parse(JSON.stringify(signed, null, 4))
    expect((await verifyPackageSignature(reformatted, [{ name: 'Example Ltd', publicKey: key.raw.toString('base64') }])).status).toBe('verified')
  })

  it('refuses a file changed after signing (an invalid signature)', async () => {
    const key = keys()
    const trusted = [{ name: 'Example Ltd', publicKey: key.raw.toString('base64') }]
    const signed = await signPkg(pkg(), key)
    expect(await verifyPackageSignature({ ...signed, permissions: ['read-workbook', 'write-workbook', 'network', 'ui'] }, trusted)).toMatchObject({ status: 'invalid', reason: expect.stringMatching(/changed after it was signed/) })
    // Even an unknown field is covered.
    expect((await verifyPackageSignature({ ...signed, extra: 1 }, trusted)).status).toBe('invalid')
    const sig = signed.signature as Record<string, string>
    const flipped = Buffer.from(sig.value, 'base64')
    flipped[0] ^= 1
    expect((await verifyPackageSignature({ ...signed, signature: { ...sig, value: flipped.toString('base64') } }, trusted)).status).toBe('invalid')
    expect((await verifyPackageSignature({ ...signed, signature: { ...sig, value: 'abc' } }, trusted)).status).toBe('invalid')
    expect((await verifyPackageSignature({ ...signed, signature: 'yes' }, trusted)).status).toBe('invalid')
    expect((await verifyPackageSignature({ ...signed, signature: { ...sig, keyId: 'nope' } }, trusted)).status).toBe('invalid')
  })

  it('treats unsigned files, unknown keys, other algorithms and browsers without Ed25519 as unverified', async () => {
    const key = keys()
    const other = keys()
    const signed = await signPkg(pkg(), key)
    expect(await verifyPackageSignature(pkg(), [{ name: 'Example Ltd', publicKey: key.raw.toString('base64') }])).toEqual({ status: 'unverified', reason: 'The package is not signed.' })
    expect(await verifyPackageSignature(signed, [{ name: 'Someone else', publicKey: other.raw.toString('base64') }])).toMatchObject({ status: 'unverified', reason: expect.stringMatching(/does not trust/) })
    expect(await verifyPackageSignature(signed, [])).toMatchObject({ status: 'unverified' })
    expect(await verifyPackageSignature({ ...signed, signature: { ...(signed.signature as object), alg: 'RSA' } }, [])).toMatchObject({ status: 'unverified', reason: expect.stringMatching(/algorithm/) })
    const noEd25519 = { importKey: () => Promise.reject(new Error('NotSupportedError')) } as unknown as SubtleCrypto
    expect(await verifyPackageSignature(signed, [{ name: 'Example Ltd', publicKey: key.raw.toString('base64') }], noEd25519)).toMatchObject({ status: 'unverified', reason: expect.stringMatching(/cannot check Ed25519/) })
    expect(await verifyPackageSignature(signed, [{ name: 'Example Ltd', publicKey: key.raw.toString('base64') }], undefined)).toMatchObject({ status: 'verified' })
  })

  describe('through the manager', () => {
    let dispose: (() => void) | null = null
    afterEach(() => dispose?.())

    it('marks a trusted signature verified, an unsigned file unverified, and refuses a tampered one', async () => {
      const engine = engineWith()
      const { manager } = managerOn(engine)
      dispose = () => {
        manager.dispose()
        engine.dispose()
      }
      const key = keys()
      manager.trustTestPublisher('Example Ltd', key.raw.toString('base64'))
      const signed = await signPkg(pkg(), key)
      const verified = await manager.prepareFile(JSON.stringify(signed))
      expect(verified).toMatchObject({ ok: true, signature: { status: 'verified', publisher: 'Example Ltd (test key)' }, origin: { kind: 'signed', publisher: 'Example Ltd (test key)' } })
      expect(await manager.prepareFile(JSON.stringify(pkg()))).toMatchObject({ ok: true, signature: { status: 'unverified' }, origin: { kind: 'file' } })
      expect(await manager.prepareFile(JSON.stringify({ ...signed, description: 'Changed.' }))).toMatchObject({ ok: false, errors: [expect.stringMatching(/changed after it was signed/)] })
    })
  })
})
