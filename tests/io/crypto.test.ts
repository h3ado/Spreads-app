import { describe, expect, it } from 'vitest'
import { PasswordRequiredError, WrongPasswordError } from '../../src/io/index'
import { CompoundFile, isEncryptedPackage } from '../../src/io/crypto'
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

  it('leaves ordinary files alone', () => {
    expect(isEncryptedPackage(fixtureBytes('names.xlsx'))).toBe(false)
    expect(isEncryptedPackage(fixtureBytes('legacy.xls'))).toBe(false)
  })
})
