import type { IWorkbookData } from '@univerjs/presets'
import { createDecipheriv, createHash, createHmac } from 'node:crypto'
import { describe, expect, it } from 'vitest'
import { CFB, compareCfbNames, writeCompoundFile } from '../../src/io/cfb'
import { agileIntegrity, CompoundFile, decryptPackage, isEncryptedPackage } from '../../src/io/crypto'
import { AGILE, dataSpaceStreams, encryptPackage } from '../../src/io/encrypt'
import { passwordStrength } from '../../src/io/password-strength'
import { encodeFile, FileReport, PasswordRequiredError, WrongPasswordError } from '../../src/io/index'
import { readCfb } from '../../src/scripts/vba/cfb'
import { exportWorkbook, importBytes } from './helpers'

/** Test password only (also written to CHECKLIST.txt for the Excel check file). */
const PASSWORD = 'Check-Pass-2026'

/** A seeded byte source, so tests that compare bytes are repeatable. */
function seeded(seed = 1): (n: number) => Uint8Array {
  let x = seed
  return (n) => {
    const out = new Uint8Array(n)
    for (let i = 0; i < n; i++) {
      x = (x * 1103515245 + 12345) >>> 0
      out[i] = x >>> 24
    }
    return out
  }
}

const book = {
  id: 'wb', name: 'Secret', appVersion: '1', locale: 'enUS', styles: {},
  sheetOrder: ['s1'],
  sheets: { s1: { id: 's1', name: 'Budget', cellData: { 0: { 0: { v: 'Item', t: 1 }, 1: { v: 'Cost', t: 1 } }, 1: { 0: { v: 'Rent', t: 1 }, 1: { v: 1200, t: 2 } }, 2: { 0: { v: 'Total', t: 1 }, 1: { f: '=SUM(B2)', v: 1200, t: 2 } } } } },
} as unknown as IWorkbookData

describe('compound file writer', () => {
  it('writes a version 3 header, FAT, directory, mini FAT and mini stream that two readers agree on', () => {
    const small = new Uint8Array(100).map((_, i) => i)
    const large = new Uint8Array(5000).map((_, i) => (i * 7) & 0xff)
    const bytes = writeCompoundFile([['Big', large], ['Store/Inner', small], ['A', new Uint8Array([1, 2, 3])]])
    const view = new DataView(bytes.buffer)
    expect([...bytes.subarray(0, 8)]).toEqual([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1])
    expect(view.getUint16(0x1a, true)).toBe(3)
    expect(view.getUint16(0x1c, true)).toBe(0xfffe)
    expect(view.getUint16(0x1e, true)).toBe(9)
    expect(view.getUint16(0x20, true)).toBe(6)
    expect(view.getUint32(0x38, true)).toBe(4096)
    expect(view.getUint32(0x2c, true)).toBe(1) // one FAT sector
    expect(view.getUint32(0x44, true)).toBe(CFB.ENDOFCHAIN) // no DIFAT sectors
    expect(view.getUint32(0x4c, true)).toBe(0) // the FAT is sector 0
    // FAT: sector 0 marks itself, the directory chain follows.
    const fat = (i: number) => view.getUint32(512 + i * 4, true)
    expect(fat(0)).toBe(CFB.FATSECT)
    const dirStart = view.getUint32(0x30, true)
    expect(dirStart).toBe(1)
    // 5 entries of 128 bytes: two directory sectors, chained.
    expect([fat(dirStart), fat(dirStart + 1)]).toEqual([dirStart + 1, CFB.ENDOFCHAIN])
    // Mini FAT: two streams under the cut-off, in one mini FAT sector.
    expect(view.getUint32(0x40, true)).toBe(1)
    const miniFat = view.getUint32(0x3c, true)
    const mini = (i: number) => view.getUint32((miniFat + 1) * 512 + i * 4, true)
    expect([mini(0), mini(1), mini(2)]).toEqual([CFB.ENDOFCHAIN, 2, CFB.ENDOFCHAIN]) // "A" 1 mini sector, "Inner" 2
    // Directory: root, then siblings sorted shorter names first; root is black, size = mini stream.
    const entries = readCfb(bytes)
    expect(entries.map((e) => `${e.type}:${e.path}`)).toEqual(expect.arrayContaining(['stream:A', 'stream:Big', 'storage:Store', 'stream:Store/Inner']))
    const ours = new CompoundFile(bytes)
    expect(ours.entries.slice(0, 5).map((e) => e.name)).toEqual(['Root Entry', 'A', 'Big', 'Store', 'Inner'])
    expect(ours.entries[0].size).toBe(3 * 64)
    expect(bytes[(dirStart + 1) * 512 + 67]).toBe(1)
    expect([...ours.stream('Big')!]).toEqual([...large])
    expect([...ours.stream('Inner')!]).toEqual([...small])
    expect([...ours.stream('A')!]).toEqual([1, 2, 3])
    expect(compareCfbNames('Zz', 'aaa')).toBeLessThan(0)
    expect(compareCfbNames('b', 'A')).toBeGreaterThan(0)
  })

  it('adds DIFAT sectors when the FAT outgrows the header (large packages)', () => {
    const size = 8 * 1024 * 1024
    const large = new Uint8Array(size)
    for (let i = 0; i < size; i += 4096) large[i] = (i / 4096) & 0xff
    const bytes = writeCompoundFile([['EncryptedPackage', large]])
    const view = new DataView(bytes.buffer)
    const fatSectors = view.getUint32(0x2c, true)
    expect(fatSectors).toBeGreaterThan(109)
    expect(view.getUint32(0x48, true)).toBe(1)
    const difat = view.getUint32(0x44, true)
    // The DIFAT sector lists the FAT sectors after the header's 109 and ends the chain.
    expect(view.getUint32((difat + 1) * 512, true)).toBe(view.getUint32(0x4c + 108 * 4, true) + 1)
    expect(view.getUint32((difat + 1) * 512 + 127 * 4, true)).toBe(CFB.ENDOFCHAIN)
    expect(view.getUint32(512 * (1 + view.getUint32(0x4c, true)) + difat * 4, true)).toBe(CFB.DIFSECT)
    const read = new CompoundFile(bytes).stream('EncryptedPackage')!
    expect(read.length).toBe(size)
    expect(read[4096 * 300]).toBe(300 & 0xff)
    expect(read[size - 4096]).toBe(((size - 4096) / 4096) & 0xff)
  })

  it('refuses names Excel cannot hold and duplicate entries', () => {
    expect(() => writeCompoundFile([['x'.repeat(32), new Uint8Array(1)]])).toThrow(/31 characters/)
    expect(() => writeCompoundFile([['A', new Uint8Array(1)], ['a', new Uint8Array(1)]])).toThrow(/Duplicate/)
  })
})

/** Decrypts with Node's own crypto (OpenSSL), independently of the WebCrypto code under test. */
function nodeDecrypt(bytes: Uint8Array, password: string): { plain: Buffer; integrity: boolean } {
  const file = new CompoundFile(bytes)
  const info = Buffer.from(file.stream('EncryptionInfo')!)
  const stream = Buffer.from(file.stream('EncryptedPackage')!)
  const xml = info.subarray(8).toString('utf8')
  const attrs = (tag: string) => Object.fromEntries([...new RegExp(`<${tag} ([^>]*)/?>`).exec(xml)![1].matchAll(/(\w+)="([^"]*)"/g)].map((m) => [m[1], m[2]]))
  const keyData = attrs('keyData')
  const encrypted = attrs('p:encryptedKey')
  const integrity = attrs('dataIntegrity')
  const sha = (...parts: Buffer[]) => createHash('sha512').update(Buffer.concat(parts)).digest()
  const le = (n: number) => { const b = Buffer.alloc(4); b.writeUInt32LE(n); return b }
  const aes = (key: Buffer, iv: Buffer, data: Buffer) => { const d = createDecipheriv('aes-256-cbc', key, iv); d.setAutoPadding(false); return Buffer.concat([d.update(data), d.final()]) }
  const salt = Buffer.from(encrypted.saltValue, 'base64')
  let h = sha(salt, Buffer.from(password, 'utf16le'))
  for (let i = 0; i < Number(encrypted.spinCount); i++) h = sha(le(i), h)
  const block = (bytes8: number[]) => sha(h, Buffer.from(bytes8)).subarray(0, 32)
  const key = aes(block([0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6]), salt, Buffer.from(encrypted.encryptedKeyValue, 'base64')).subarray(0, 32)
  const dataSalt = Buffer.from(keyData.saltValue, 'base64')
  const size = Number(stream.readBigUInt64LE(0))
  const parts: Buffer[] = []
  for (let i = 0, at = 8; at < stream.length; i++, at += 4096) parts.push(aes(key, sha(dataSalt, le(i)).subarray(0, 16), stream.subarray(at, Math.min(stream.length, at + 4096))))
  const hmacKey = aes(key, sha(dataSalt, Buffer.from([0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6])).subarray(0, 16), Buffer.from(integrity.encryptedHmacKey, 'base64'))
  const hmacValue = aes(key, sha(dataSalt, Buffer.from([0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33])).subarray(0, 16), Buffer.from(integrity.encryptedHmacValue, 'base64'))
  return { plain: Buffer.concat(parts).subarray(0, size), integrity: createHmac('sha512', hmacKey).update(stream).digest().equals(hmacValue) }
}

describe('password-protected .xlsx export (Agile encryption)', () => {
  it('encrypts with Excel\'s parameters; the importer and an independent decryptor get the identical package back', async () => {
    const plain = await exportWorkbook(book)
    const bytes = await encryptPackage(plain, PASSWORD)
    expect(isEncryptedPackage(bytes)).toBe(true)
    const file = new CompoundFile(bytes)
    const info = file.stream('EncryptionInfo')!
    expect([...info.subarray(0, 8)]).toEqual([4, 0, 4, 0, 0x40, 0, 0, 0])
    const xml = new TextDecoder().decode(info.subarray(8))
    expect(xml).toMatch(/^<\?xml version="1.0" encoding="UTF-8" standalone="yes"\?>\r\n<encryption /)
    expect(xml).toContain('<keyData saltSize="16" blockSize="16" keyBits="256" hashSize="64" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="SHA512" saltValue="')
    expect(xml).toContain('<p:encryptedKey spinCount="100000" ')
    expect(xml).not.toContain(PASSWORD)
    expect(new TextDecoder('latin1').decode(bytes)).not.toContain(PASSWORD)
    // EncryptedPackage: size, then whole AES blocks.
    const stream = file.stream('EncryptedPackage')!
    expect(Number(new DataView(stream.buffer, stream.byteOffset).getBigUint64(0, true))).toBe(plain.length)
    expect((stream.length - 8) % 16).toBe(0)
    expect(stream.length - 8).toBe(Math.ceil(plain.length / 16) * 16)

    const decrypted = await decryptPackage(bytes, PASSWORD)
    expect(Buffer.from(decrypted).equals(Buffer.from(plain))).toBe(true)
    const independent = nodeDecrypt(bytes, PASSWORD)
    expect(independent.plain.equals(Buffer.from(plain))).toBe(true)
    expect(independent.integrity).toBe(true)
    expect(await agileIntegrity(bytes, PASSWORD)).toBe(true)
  }, 60_000)

  it('writes the \\x06DataSpaces storage Excel expects', async () => {
    const sizes = Object.fromEntries(dataSpaceStreams().map(([path, data]) => [path.replace(/\u0006/g, '^F'), data.length]))
    expect(sizes).toEqual({
      '^FDataSpaces/Version': 76,
      '^FDataSpaces/DataSpaceMap': 112,
      '^FDataSpaces/DataSpaceInfo/StrongEncryptionDataSpace': 64,
      '^FDataSpaces/TransformInfo/StrongEncryptionTransform/^FPrimary': 200,
    })
    const bytes = await encryptPackage(await exportWorkbook(book), PASSWORD, { spinCount: 10, random: seeded() })
    const paths = readCfb(bytes).map((e) => e.path)
    expect(paths).toEqual(expect.arrayContaining(['EncryptionInfo', 'EncryptedPackage', '\u0006DataSpaces/Version', '\u0006DataSpaces/DataSpaceMap', '\u0006DataSpaces/DataSpaceInfo/StrongEncryptionDataSpace', '\u0006DataSpaces/TransformInfo/StrongEncryptionTransform/\u0006Primary']))
    const map = readCfb(bytes).find((e) => e.path === '\u0006DataSpaces/DataSpaceMap')!.data
    expect(new TextDecoder('utf-16le').decode(map.subarray(24, 56))).toBe('EncryptedPackage')
  })

  it('is repeatable with a seeded random source and differs with another seed', async () => {
    const plain = await exportWorkbook(book)
    const a = await encryptPackage(plain, PASSWORD, { spinCount: 10, random: seeded(7) })
    const b = await encryptPackage(plain, PASSWORD, { spinCount: 10, random: seeded(7) })
    const c = await encryptPackage(plain, PASSWORD, { spinCount: 10, random: seeded(8) })
    expect(Buffer.from(a).equals(Buffer.from(b))).toBe(true)
    expect(Buffer.from(a).equals(Buffer.from(c))).toBe(false)
  })

  it('round-trips packages of every segment boundary size', async () => {
    for (const length of [2, 15, 16, 4095, 4096, 4097, 8192 + 5]) {
      const plain = new Uint8Array(length).map((_, i) => (i * 31 + 7) & 0xff)
      plain[0] = 0x50
      plain[1] = 0x4b
      const bytes = await encryptPackage(plain, 'p', { spinCount: 3, random: seeded(length) })
      expect([...(await decryptPackage(bytes, 'p'))]).toEqual([...plain])
      expect(nodeDecrypt(bytes, 'p').integrity).toBe(true)
    }
  })

  it('detects a changed package through the integrity HMAC', async () => {
    const bytes = await encryptPackage(await exportWorkbook(book), PASSWORD, { spinCount: 10, random: seeded(3) })
    const tampered = bytes.slice()
    // The EncryptedPackage stream is the only large stream: change a byte at its end.
    tampered[tampered.length - 600] ^= 1
    expect(await agileIntegrity(tampered, PASSWORD)).toBe(false)
  })

  it('imports in the app with the password, refuses no password and a wrong one, and reports without the password', async () => {
    const report = new FileReport()
    const bytes = await encodeFile('xlsx', book, { report, password: PASSWORD })
    expect(isEncryptedPackage(bytes)).toBe(true)
    const lines = report.items.map((item) => `${item.part}: ${item.message}`)
    expect(lines).toContain('Security: The workbook was encrypted with a password (Agile encryption: AES-256, SHA-512, 100,000 rounds). The password is not kept anywhere: without it the file cannot be opened, here or in Excel.')
    expect(JSON.stringify(report.items)).not.toContain(PASSWORD)

    await expect(importBytes('Secret.xlsx', bytes)).rejects.toBeInstanceOf(PasswordRequiredError)
    await expect(importBytes('Secret.xlsx', bytes, 'check-pass-2026')).rejects.toBeInstanceOf(WrongPasswordError)
    const opened = await importBytes('Secret.xlsx', bytes, PASSWORD)
    const sheet = opened.sheet('Budget')
    expect(sheet.cellData![1][1].v).toBe(1200)
    expect(sheet.cellData![2][1].f).toBe('=SUM(B2)')
    expect(opened.report.items.find((item) => item.part === 'Security')?.message).toMatch(/encrypts a copy again/)
    expect(JSON.stringify(opened.workbook)).not.toContain(PASSWORD)
  }, 60_000)

  it('encrypts .xlsm too, and leaves exports without a password plain', async () => {
    const xlsm = await encodeFile('xlsm', book, { password: 'x', report: new FileReport() })
    expect(isEncryptedPackage(xlsm)).toBe(true)
    const plain = await encodeFile('xlsx', book, {})
    expect([plain[0], plain[1]]).toEqual([0x50, 0x4b])
    await expect(encryptPackage(plain, '')).rejects.toThrow(/password is needed/)
    expect(AGILE.spinCount).toBe(100_000)
  }, 60_000)

  it('rates password strength for the dialog hint', () => {
    expect(passwordStrength('').score).toBe(0)
    expect(passwordStrength('abc').score).toBe(1)
    expect(passwordStrength('abcdefgh1').score).toBe(2)
    expect(passwordStrength('Correct-Horse-9').score).toBe(3)
    expect(passwordStrength('correct horse battery staple').score).toBe(3)
  })
})
