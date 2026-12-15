import { PasswordRequiredError, WrongPasswordError } from './errors'
import { descendants, ensureDom, parseXml } from './xlsx/xml'

/**
 * Password-protected Office files ([MS-OFFCRYPTO]).
 *
 * An encrypted .xlsx is not a zip: it is an OLE compound file ([MS-CFB]) holding an
 * `EncryptionInfo` stream (how the key is derived) and an `EncryptedPackage` stream
 * (the real .xlsx, encrypted). Both schemes Excel writes are handled:
 *
 * - Agile encryption (Excel 2010 and later): AES with a key derived by iterated
 *   SHA-512 (or SHA-1/256/384) from the password; the package is encrypted in 4096-byte
 *   segments, each with its own IV.
 * - Standard encryption (Excel 2007): AES-128 in ECB mode, key from 50,000 rounds of
 *   SHA-1.
 *
 * Everything runs on WebCrypto in memory. The password is used to derive the key
 * and then dropped: it is never stored, logged or sent anywhere.
 */

// ------------------------------------------------------------------ compound file

const SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]
const END_OF_CHAIN = 0xfffffffe
const FREE = 0xffffffff

interface DirectoryEntry { name: string; type: number; start: number; size: number }

/** Minimal reader for [MS-CFB] compound files: enough to read named streams. */
export class CompoundFile {
  private readonly view: DataView
  private readonly sectorSize: number
  private readonly miniSectorSize: number
  private readonly miniCutoff: number
  private readonly fat: number[] = []
  private readonly miniFat: number[] = []
  readonly entries: DirectoryEntry[] = []
  private miniStream: Uint8Array = new Uint8Array()

  constructor(private readonly bytes: Uint8Array) {
    if (!SIGNATURE.every((b, i) => bytes[i] === b)) throw new Error('Not a compound file.')
    this.view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
    this.sectorSize = 1 << this.view.getUint16(0x1e, true)
    this.miniSectorSize = 1 << this.view.getUint16(0x20, true)
    this.miniCutoff = this.view.getUint32(0x38, true)
    const fatSectors = this.view.getUint32(0x2c, true)
    const firstDirectory = this.view.getUint32(0x30, true)
    const firstMiniFat = this.view.getUint32(0x3c, true)
    let difatSector = this.view.getUint32(0x44, true)

    // The FAT's own sectors: 109 listed in the header, the rest in a DIFAT chain.
    const fatSectorList: number[] = []
    for (let i = 0; i < 109 && fatSectorList.length < fatSectors; i++) fatSectorList.push(this.view.getUint32(0x4c + i * 4, true))
    const perSector = this.sectorSize / 4
    let guard = 0
    while (fatSectorList.length < fatSectors && difatSector !== END_OF_CHAIN && difatSector !== FREE && guard++ < 1e6) {
      const base = this.offset(difatSector)
      for (let i = 0; i < perSector - 1 && fatSectorList.length < fatSectors; i++) fatSectorList.push(this.view.getUint32(base + i * 4, true))
      difatSector = this.view.getUint32(base + (perSector - 1) * 4, true)
    }
    for (const sector of fatSectorList) {
      const base = this.offset(sector)
      for (let i = 0; i < perSector; i++) this.fat.push(this.view.getUint32(base + i * 4, true))
    }
    const directory = this.chain(firstDirectory)
    for (let at = 0; at + 128 <= directory.length; at += 128) {
      const entry = new DataView(directory.buffer, directory.byteOffset + at, 128)
      const nameLength = entry.getUint16(64, true)
      let name = ''
      for (let i = 0; i < Math.max(0, nameLength / 2 - 1); i++) name += String.fromCharCode(entry.getUint16(i * 2, true))
      this.entries.push({ name, type: entry.getUint8(66), start: entry.getUint32(116, true), size: entry.getUint32(120, true) })
    }
    if (firstMiniFat !== END_OF_CHAIN && firstMiniFat !== FREE) {
      const table = this.chain(firstMiniFat)
      const tableView = new DataView(table.buffer, table.byteOffset, table.byteLength)
      for (let i = 0; i + 4 <= table.length; i += 4) this.miniFat.push(tableView.getUint32(i, true))
    }
    const root = this.entries.find((entry) => entry.type === 5)
    if (root) this.miniStream = this.chain(root.start).subarray(0, root.size)
  }

  private offset(sector: number): number {
    return (sector + 1) * this.sectorSize
  }

  private chain(start: number): Uint8Array {
    const parts: Uint8Array[] = []
    let sector = start
    let guard = 0
    while (sector !== END_OF_CHAIN && sector !== FREE && sector < this.fat.length && guard++ < 1e7) {
      const base = this.offset(sector)
      parts.push(this.bytes.subarray(base, base + this.sectorSize))
      sector = this.fat[sector]
    }
    return concat(parts)
  }

  private miniChain(start: number, size: number): Uint8Array {
    const parts: Uint8Array[] = []
    let sector = start
    let guard = 0
    while (sector !== END_OF_CHAIN && sector !== FREE && guard++ < 1e7) {
      const base = sector * this.miniSectorSize
      parts.push(this.miniStream.subarray(base, base + this.miniSectorSize))
      sector = this.miniFat[sector] ?? END_OF_CHAIN
    }
    return concat(parts).subarray(0, size)
  }

  /** A stream's bytes by name (case-insensitive), or null. */
  stream(name: string): Uint8Array | null {
    const entry = this.entries.find((candidate) => candidate.type === 2 && candidate.name.toLowerCase() === name.toLowerCase())
    if (!entry) return null
    return entry.size < this.miniCutoff ? this.miniChain(entry.start, entry.size) : this.chain(entry.start).subarray(0, entry.size)
  }
}

export function concat(parts: Uint8Array[]): Uint8Array {
  const out = new Uint8Array(parts.reduce((n, part) => n + part.length, 0))
  let at = 0
  for (const part of parts) {
    out.set(part, at)
    at += part.length
  }
  return out
}

/** True for a compound file holding an encrypted Office package. */
export function isEncryptedPackage(bytes: Uint8Array): boolean {
  try {
    const file = new CompoundFile(bytes)
    return file.entries.some((entry) => entry.name === 'EncryptionInfo') && file.entries.some((entry) => entry.name === 'EncryptedPackage')
  } catch {
    return false
  }
}

// ------------------------------------------------------------------ crypto helpers

export const subtle = () => {
  const api = globalThis.crypto?.subtle
  if (!api) throw new Error('This browser cannot decrypt files (WebCrypto is not available).')
  return api
}

export const HASHES: Record<string, string> = { SHA1: 'SHA-1', 'SHA-1': 'SHA-1', SHA256: 'SHA-256', 'SHA-256': 'SHA-256', SHA384: 'SHA-384', 'SHA-384': 'SHA-384', SHA512: 'SHA-512', 'SHA-512': 'SHA-512' }

export async function hash(algorithm: string, ...parts: Uint8Array[]): Promise<Uint8Array> {
  return new Uint8Array(await subtle().digest(algorithm, concat(parts) as BufferSource))
}

export function utf16le(text: string): Uint8Array {
  const out = new Uint8Array(text.length * 2)
  for (let i = 0; i < text.length; i++) {
    out[i * 2] = text.charCodeAt(i) & 0xff
    out[i * 2 + 1] = text.charCodeAt(i) >> 8
  }
  return out
}

export function uint32le(n: number): Uint8Array {
  const out = new Uint8Array(4)
  new DataView(out.buffer).setUint32(0, n >>> 0, true)
  return out
}

export function base64(text: string): Uint8Array {
  const binary = atob(text.replace(/\s+/g, ''))
  const out = new Uint8Array(binary.length)
  for (let i = 0; i < binary.length; i++) out[i] = binary.charCodeAt(i)
  return out
}

/** Fits a derived hash to the key size: cut, or padded with 0x36 ([MS-OFFCRYPTO] 2.3.4.11). */
export function fit(bytes: Uint8Array, length: number, pad = 0x36): Uint8Array {
  if (bytes.length >= length) return bytes.slice(0, length)
  const out = new Uint8Array(length).fill(pad)
  out.set(bytes)
  return out
}

/**
 * AES-CBC decryption without padding. WebCrypto always expects PKCS#7 padding, so
 * one extra block is appended that decrypts to a full padding block.
 */
async function aesCbcDecryptRaw(keyBytes: Uint8Array, iv: Uint8Array, data: Uint8Array): Promise<Uint8Array> {
  if (!data.length) return new Uint8Array()
  if (data.length % 16) throw new WrongPasswordError()
  const key = await subtle().importKey('raw', keyBytes as BufferSource, 'AES-CBC', false, ['encrypt', 'decrypt'])
  const last = data.subarray(data.length - 16)
  const padding = new Uint8Array(16).fill(16)
  const extra = new Uint8Array(await subtle().encrypt({ name: 'AES-CBC', iv: last as BufferSource }, key, padding as BufferSource)).subarray(0, 16)
  const plain = await subtle().decrypt({ name: 'AES-CBC', iv: iv as BufferSource }, key, concat([data, extra]) as BufferSource)
  return new Uint8Array(plain)
}

/** AES-ECB decryption (Standard encryption), done as CBC with each block's chaining undone. */
async function aesEcbDecrypt(keyBytes: Uint8Array, data: Uint8Array): Promise<Uint8Array> {
  const cbc = await aesCbcDecryptRaw(keyBytes, new Uint8Array(16), data)
  for (let i = 16; i < cbc.length; i++) cbc[i] ^= data[i - 16]
  return cbc
}

// ------------------------------------------------------------------ Agile encryption

/** Most password hashing rounds an encrypted file may ask for (Excel uses 100,000). */
export const MAX_SPIN_COUNT = 10_000_000

export const BLOCK_VERIFIER_INPUT = new Uint8Array([0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79])
export const BLOCK_VERIFIER_VALUE = new Uint8Array([0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e])
export const BLOCK_KEY = new Uint8Array([0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6])

/** The attributes of the first element with a given local name in the XML descriptor. */
function attributes(doc: Document | null, localName: string): Record<string, string> {
  const el = descendants(doc, localName)[0]
  const out: Record<string, string> = {}
  if (!el) return out
  for (let i = 0; i < el.attributes.length; i++) out[el.attributes[i].localName] = el.attributes[i].value
  return out
}

async function agileKey(info: Document | null, password: string): Promise<{ key: Uint8Array; keyData: Record<string, string> }> {
  const keyData = attributes(info, 'keyData')
  const encrypted = attributes(info, 'encryptedKey')
  if (!encrypted.saltValue || !keyData.saltValue) throw new Error('The encryption descriptor is not supported.')
  if ((encrypted.cipherAlgorithm ?? 'AES') !== 'AES' || (encrypted.cipherChaining ?? 'ChainingModeCBC') !== 'ChainingModeCBC') {
    throw new Error(`This file uses ${encrypted.cipherAlgorithm}/${encrypted.cipherChaining} encryption, which is not supported.`)
  }
  const algorithm = HASHES[(encrypted.hashAlgorithm ?? 'SHA512').toUpperCase()]
  if (!algorithm) throw new Error(`Hash algorithm ${encrypted.hashAlgorithm} is not supported.`)
  const salt = base64(encrypted.saltValue)
  const spin = Number(encrypted.spinCount ?? 100000)
  // Excel writes 100,000. A file asking for billions would keep the app hashing for hours.
  if (!Number.isInteger(spin) || spin < 0 || spin > MAX_SPIN_COUNT) throw new Error(`This file asks for ${Number.isFinite(spin) ? spin.toLocaleString('en-US') : 'an invalid number of'} password hashing rounds (Excel uses 100,000; the limit is ${MAX_SPIN_COUNT.toLocaleString('en-US')}), so it was not opened. It may be damaged or built to hang the app.`)
  const keyBytes = Number(encrypted.keyBits ?? 256) / 8
  const hashSize = Number(encrypted.hashSize ?? 64)

  let h = await hash(algorithm, salt, utf16le(password))
  for (let i = 0; i < spin; i++) h = await hash(algorithm, uint32le(i), h)
  const derive = async (block: Uint8Array) => fit(await hash(algorithm, h, block), keyBytes)

  // Check the password before using the key: the verifier hash must match.
  const verifierInput = await aesCbcDecryptRaw(await derive(BLOCK_VERIFIER_INPUT), salt, base64(encrypted.encryptedVerifierHashInput))
  const verifierHash = await aesCbcDecryptRaw(await derive(BLOCK_VERIFIER_VALUE), salt, base64(encrypted.encryptedVerifierHashValue))
  const expected = await hash(algorithm, verifierInput.subarray(0, Number(encrypted.saltSize ?? 16)))
  if (!expected.subarray(0, hashSize).every((b, i) => b === verifierHash[i])) throw new WrongPasswordError()
  const key = (await aesCbcDecryptRaw(await derive(BLOCK_KEY), salt, base64(encrypted.encryptedKeyValue))).slice(0, keyBytes)
  return { key, keyData }
}

async function agileDecrypt(info: Document | null, packageStream: Uint8Array, password: string): Promise<Uint8Array> {
  const { key, keyData } = await agileKey(info, password)
  const algorithm = HASHES[(keyData.hashAlgorithm ?? 'SHA512').toUpperCase()] ?? 'SHA-512'
  const salt = base64(keyData.saltValue)
  const blockSize = Number(keyData.blockSize ?? 16)
  const size = Number(new DataView(packageStream.buffer, packageStream.byteOffset, 8).getBigUint64(0, true))
  const body = packageStream.subarray(8)
  const SEGMENT = 4096
  const parts: Uint8Array[] = []
  for (let i = 0, at = 0; at < body.length; i++, at += SEGMENT) {
    const segment = body.subarray(at, Math.min(body.length, at + SEGMENT))
    const usable = segment.subarray(0, segment.length - (segment.length % 16))
    const iv = fit(await hash(algorithm, salt, uint32le(i)), blockSize)
    parts.push(await aesCbcDecryptRaw(key, iv, usable))
  }
  return concat(parts).subarray(0, size)
}

/** Block keys for the data integrity HMAC ([MS-OFFCRYPTO] 2.3.4.14). */
export const BLOCK_INTEGRITY_KEY = new Uint8Array([0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6])
export const BLOCK_INTEGRITY_VALUE = new Uint8Array([0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33])

/**
 * Checks an Agile file's data integrity HMAC (keyed HMAC over the whole EncryptedPackage
 * stream). Import does not require it (files from other writers often leave it empty);
 * tests use it to check what src/io/encrypt.ts writes. Throws WrongPasswordError for a
 * wrong password.
 */
export async function agileIntegrity(bytes: Uint8Array, password: string): Promise<boolean> {
  await ensureDom()
  const file = new CompoundFile(bytes)
  const infoStream = file.stream('EncryptionInfo')
  const packageStream = file.stream('EncryptedPackage')
  if (!infoStream || !packageStream) return false
  const info = parseXml(new TextDecoder().decode(infoStream.subarray(8)))
  const { key, keyData } = await agileKey(info, password)
  const integrity = attributes(info, 'dataIntegrity')
  if (!integrity.encryptedHmacKey || !integrity.encryptedHmacValue) return false
  const algorithm = HASHES[(keyData.hashAlgorithm ?? 'SHA512').toUpperCase()] ?? 'SHA-512'
  const hashSize = Number(keyData.hashSize ?? 64)
  const blockSize = Number(keyData.blockSize ?? 16)
  const salt = base64(keyData.saltValue)
  const ivKey = fit(await hash(algorithm, salt, BLOCK_INTEGRITY_KEY), blockSize)
  const ivValue = fit(await hash(algorithm, salt, BLOCK_INTEGRITY_VALUE), blockSize)
  const hmacKey = (await aesCbcDecryptRaw(key, ivKey, base64(integrity.encryptedHmacKey))).subarray(0, hashSize)
  const expected = (await aesCbcDecryptRaw(key, ivValue, base64(integrity.encryptedHmacValue))).subarray(0, hashSize)
  const hmac = await subtle().importKey('raw', hmacKey as BufferSource, { name: 'HMAC', hash: algorithm }, false, ['sign'])
  const actual = new Uint8Array(await subtle().sign('HMAC', hmac, packageStream as BufferSource))
  return actual.length === expected.length && actual.every((b, i) => b === expected[i])
}

// ------------------------------------------------------------------ Standard encryption

async function standardDecrypt(info: Uint8Array, packageStream: Uint8Array, password: string): Promise<Uint8Array> {
  const view = new DataView(info.buffer, info.byteOffset, info.byteLength)
  const headerSize = view.getUint32(8, true)
  const header = 12
  const algId = view.getUint32(header + 8, true)
  const keyBits = view.getUint32(header + 16, true) || 128
  if (algId !== 0x660e && algId !== 0x660f && algId !== 0x6610) throw new Error('This file uses RC4 encryption, which is not supported.')
  let at = header + headerSize
  const saltSize = view.getUint32(at, true)
  const salt = info.subarray(at + 4, at + 4 + saltSize)
  at += 4 + saltSize
  const encryptedVerifier = info.subarray(at, at + 16)
  const verifierHashSize = view.getUint32(at + 16, true)
  const encryptedVerifierHash = info.subarray(at + 20, at + 20 + 32)

  let h = await hash('SHA-1', salt, utf16le(password))
  for (let i = 0; i < 50000; i++) h = await hash('SHA-1', uint32le(i), h)
  h = await hash('SHA-1', h, uint32le(0))
  const x1 = await hash('SHA-1', h.map((b, i) => b ^ 0x36).slice(0, 20), new Uint8Array(44).fill(0x36))
  const x2 = await hash('SHA-1', h.map((b) => b ^ 0x5c).slice(0, 20), new Uint8Array(44).fill(0x5c))
  const key = concat([x1, x2]).slice(0, keyBits / 8)

  const verifier = await aesEcbDecrypt(key, encryptedVerifier)
  const verifierHash = await aesEcbDecrypt(key, encryptedVerifierHash)
  const expected = await hash('SHA-1', verifier)
  if (!expected.subarray(0, verifierHashSize).every((b, i) => b === verifierHash[i])) throw new WrongPasswordError()
  const size = Number(new DataView(packageStream.buffer, packageStream.byteOffset, 8).getBigUint64(0, true))
  const body = packageStream.subarray(8)
  return (await aesEcbDecrypt(key, body.subarray(0, body.length - (body.length % 16)))).subarray(0, size)
}

// ------------------------------------------------------------------ entry point

/** Decrypts an encrypted Office package into the plain .xlsx bytes. */
export async function decryptPackage(bytes: Uint8Array, password: string | undefined): Promise<Uint8Array> {
  if (password === undefined || password === '') throw new PasswordRequiredError()
  const file = new CompoundFile(bytes)
  const info = file.stream('EncryptionInfo')
  const packageStream = file.stream('EncryptedPackage')
  if (!info || !packageStream) throw new Error('The file is encrypted in a way this app does not recognise.')
  const view = new DataView(info.buffer, info.byteOffset, info.byteLength)
  const major = view.getUint16(0, true)
  const minor = view.getUint16(2, true)
  let plain: Uint8Array
  if (major === 4 && minor === 4) {
    await ensureDom()
    plain = await agileDecrypt(parseXml(new TextDecoder().decode(info.subarray(8))), packageStream, password)
  }
  else if ((major === 3 || major === 4) && minor === 2) plain = await standardDecrypt(info, packageStream, password)
  else throw new Error(`Encryption version ${major}.${minor} is not supported.`)
  // A decrypted package is a zip; anything else means the key was wrong after all.
  if (plain[0] !== 0x50 || plain[1] !== 0x4b) throw new WrongPasswordError()
  return plain
}
