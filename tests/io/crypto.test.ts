import { describe, expect, it } from 'vitest'
import { PasswordRequiredError, WrongPasswordError } from '../../src/io/index'
import { CompoundFile, isEncryptedPackage, MAX_SPIN_COUNT } from '../../src/io/crypto'
import { fixtureBytes, importBytes } from './helpers'

/**
 * The encrypted fixtures are made by scripts/xlsx-make-fixtures.mjs with Node's own
 * crypto (OpenSSL), independently of the WebCrypto code under test, following
 * [MS-OFFCRYPTO]. Test password only.
 */
const PASSWORD = 'Fixture-Pass-2026'

describe('password-protected workbooks', () => {
  it.each(['encrypted-agile.xlsx', 'encrypted-standard.xlsx'])('%s: detects, asks for the password, refuses a wrong one, opens with the right one', async (name) => {
    const bytes = fixtureBytes(name)
    expect(isEncryptedPackage(bytes)).toBe(true)
    expect(new CompoundFile(bytes).entries.map((entry) => entry.name)).toEqual(['Root Entry', 'EncryptionInfo', 'EncryptedPackage', ''])
    await expect(importBytes(name, bytes)).rejects.toBeInstanceOf(PasswordRequiredError)
    await expect(importBytes(name, bytes, 'wrong password')).rejects.toBeInstanceOf(WrongPasswordError)
    const book = await importBytes(name, bytes, PASSWORD)
    expect(book.sheet('Rich').cellData![0][0].v).toBe('Plain bold red and italic big')
    expect(book.report.items.some((item) => item.part === 'Security')).toBe(true)
    // The password appears nowhere in what the import returns.
    expect(JSON.stringify(book.workbook)).not.toContain(PASSWORD)
    expect(JSON.stringify(book.report.items)).not.toContain(PASSWORD)
  }, 60_000)

  it('refuses a file that asks for an absurd number of hashing rounds, with a clear error', async () => {
    const bytes = fixtureBytes('encrypted-agile.xlsx').slice()
    // Same length, so the compound file stays valid: spinCount="100000" becomes "9e9999" (infinite).
    const text = new TextDecoder('latin1').decode(bytes)
    const at = text.indexOf('spinCount="100000"')
    expect(at).toBeGreaterThan(0)
    bytes.set(new TextEncoder().encode('spinCount="9e9999"'), at)
    await expect(importBytes('encrypted-agile.xlsx', bytes, PASSWORD)).rejects.toThrow(/hashing rounds/)
  })

  it('caps the rounds a sheet protection hash may ask for', async () => {
    const { iteratedHash } = await import('../../src/workbook/protection/hash')
    await expect(iteratedHash('x', new Uint8Array(16), 2_000_000_000)).rejects.toThrow(/too many hashing rounds/)
    expect(MAX_SPIN_COUNT).toBe(10_000_000)
  })

  it('leaves ordinary files alone', () => {
    expect(isEncryptedPackage(fixtureBytes('names.xlsx'))).toBe(false)
    expect(isEncryptedPackage(fixtureBytes('legacy.xls'))).toBe(false)
  })
})

describe('zip packages that unpack to too much', () => {
  it('refuses before unpacking, by the sizes the package declares', async () => {
    const { default: JSZip } = await import('jszip')
    const { checkZipSizes, XlsxPackage, ZipTooLargeError } = await import('../../src/io/xlsx/package')
    const zip = new JSZip()
    zip.file('a.xml', 'x'.repeat(600))
    zip.file('b.xml', 'y'.repeat(300))
    const bytes = await zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
    const limits = { totalBytes: 800, entryBytes: 1000, entries: 10 }
    await expect(XlsxPackage.load(bytes, limits)).rejects.toThrow(/unpacks to more than/)
    await expect(XlsxPackage.load(bytes, { ...limits, entryBytes: 500, totalBytes: 10_000 })).rejects.toBeInstanceOf(ZipTooLargeError)
    await expect(XlsxPackage.load(bytes, { ...limits, entries: 1, totalBytes: 10_000 })).rejects.toThrow(/2 parts/)
    const loaded = await JSZip.loadAsync(bytes)
    expect(() => checkZipSizes(loaded, { totalBytes: 10_000, entryBytes: 1000, entries: 10 })).not.toThrow()
  })
})
