import { describe, expect, it } from 'vitest'
import { hashAttributes, hashOf, hashPassword, iteratedHash, legacyHash, toBase64, verifyPassword, withoutHash } from '../../src/workbook/protection/hash'

describe('protection password hashes', () => {
  it('computes the legacy 16-bit hash like Excel (and openpyxl)', () => {
    expect(legacyHash('password')).toBe('83AF')
    expect(legacyHash('test')).toBe('CBEB')
    expect(legacyHash('')).toBe('CE4B')
  })

  it('computes the iterated SHA-512 hash (checked against Python hashlib)', async () => {
    const salt = new Uint8Array(Array.from({ length: 16 }, (_, i) => i))
    const hash = await iteratedHash('test', salt, 1000)
    expect(toBase64(hash)).toBe('ASAtPH5TRrpFRcBSXKWEhBYJyvKUVKhkyqzCQiIlAuMYA7I6C5+HNi3JPwPsyvBmfs8GvNTjel2wF/kk/eMsKQ==')
  })

  it('hashes with a random salt and verifies, never keeping the password', async () => {
    const hash = await hashPassword('secret', 50)
    expect(hash.algorithmName).toBe('SHA-512')
    expect(JSON.stringify(hash)).not.toContain('secret')
    expect(await verifyPassword(hash, 'secret')).toBe(true)
    expect(await verifyPassword(hash, 'Secret')).toBe(false)
    const other = await hashPassword('secret', 50)
    expect(other.saltValue).not.toBe(hash.saltValue)
  })

  it('reads hashes from element attributes, with prefixes', async () => {
    expect(hashOf({ sheet: '1', password: 'CBEB' })).toEqual({ legacy: 'CBEB' })
    expect(await verifyPassword(hashOf({ password: 'CBEB' })!, 'test')).toBe(true)
    const hash = await hashPassword('x', 10)
    const attrs = { lockStructure: '1', ...hashAttributes(hash, 'workbook') }
    expect(Object.keys(attrs)).toContain('workbookHashValue')
    expect(hashOf(attrs, 'workbook')).toEqual(hash)
    expect(withoutHash(attrs, 'workbook')).toEqual({ lockStructure: '1' })
    expect(hashOf({ sheet: '1' })).toBeNull()
  })
})
