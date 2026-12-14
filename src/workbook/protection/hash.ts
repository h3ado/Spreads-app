/**
 * Excel's protection password hashes (ECMA-376 Part 1, 18.2.29 / 18.3.1.85).
 *
 * The app never keeps a protection password: protecting stores Excel's
 * iterated SHA-512 hash (random 16-byte salt, 100,000 spins), and lifting the
 * protection checks a typed password against whatever hash the sheet has,
 * including the legacy 16-bit `password` hash older files and some writers use.
 * WebCrypto only (browser and Node 20+).
 */

export const SPIN_COUNT = 100_000

/** Hash attributes as they appear on <sheetProtection>, <protectedRange>, … */
export interface PasswordHash {
  algorithmName: string
  hashValue: string
  saltValue: string
  spinCount: string
}

const ALGORITHMS: Record<string, string> = { 'SHA-512': 'SHA-512', 'SHA-384': 'SHA-384', 'SHA-256': 'SHA-256', 'SHA-1': 'SHA-1', SHA512: 'SHA-512', SHA256: 'SHA-256', SHA384: 'SHA-384', SHA1: 'SHA-1' }

function subtle(): SubtleCrypto {
  const value = globalThis.crypto?.subtle
  if (!value) throw new Error('This browser cannot compute password hashes (WebCrypto is missing).')
  return value
}

function utf16le(text: string): Uint8Array {
  const out = new Uint8Array(text.length * 2)
  for (let i = 0; i < text.length; i++) {
    const code = text.charCodeAt(i)
    out[i * 2] = code & 0xff
    out[i * 2 + 1] = code >> 8
  }
  return out
}

export function toBase64(bytes: Uint8Array): string {
  let binary = ''
  for (const byte of bytes) binary += String.fromCharCode(byte)
  return btoa(binary)
}

export function fromBase64(text: string): Uint8Array {
  const binary = atob(text)
  const out = new Uint8Array(binary.length)
  for (let i = 0; i < binary.length; i++) out[i] = binary.charCodeAt(i)
  return out
}

/** H0 = H(salt + password); Hn = H(Hn-1 + n as 32-bit little-endian), n = 0..spinCount-1. */
export async function iteratedHash(password: string, salt: Uint8Array, spinCount: number, algorithm = 'SHA-512'): Promise<Uint8Array> {
  const name = ALGORITHMS[algorithm.toUpperCase()] ?? ALGORITHMS[algorithm]
  if (!name) throw new Error(`Passwords hashed with ${algorithm} cannot be checked in this app.`)
  // A file's protection may ask for any number of rounds; Excel uses 100,000 (as src/io/crypto.ts limits it).
  if (!Number.isInteger(spinCount) || spinCount < 0 || spinCount > 10_000_000) throw new Error('This password hash asks for too many hashing rounds to check (the limit is 10,000,000).')
  const crypto = subtle()
  const pw = utf16le(password)
  const first = new Uint8Array(salt.length + pw.length)
  first.set(salt)
  first.set(pw, salt.length)
  let hash = new Uint8Array(await crypto.digest(name, first))
  const buffer = new Uint8Array(hash.length + 4)
  const view = new DataView(buffer.buffer)
  for (let i = 0; i < spinCount; i++) {
    buffer.set(hash)
    view.setUint32(hash.length, i, true)
    hash = new Uint8Array(await crypto.digest(name, buffer))
  }
  return hash
}

/** A new Excel-compatible SHA-512 hash of `password`, with a random salt. */
export async function hashPassword(password: string, spinCount = SPIN_COUNT): Promise<PasswordHash> {
  const salt = new Uint8Array(16)
  globalThis.crypto.getRandomValues(salt)
  const hash = await iteratedHash(password, salt, spinCount)
  return { algorithmName: 'SHA-512', hashValue: toBase64(hash), saltValue: toBase64(salt), spinCount: String(spinCount) }
}

/** Excel's legacy 16-bit password verifier, as four upper-case hex digits. */
export function legacyHash(password: string): string {
  let hash = 0
  for (let i = 0; i < password.length; i++) {
    const value = password.charCodeAt(i) << (i + 1)
    const rotated = value >> 15
    hash ^= (value & 0x7fff) | rotated
  }
  hash ^= password.length
  hash ^= 0xce4b
  return hash.toString(16).toUpperCase().padStart(4, '0')
}

/**
 * Hash attributes found on an element, under a prefix (`workbook` for
 * <workbookProtection>'s workbookHashValue, … ). Null when there is no password.
 */
export function hashOf(attrs: Record<string, string> | null | undefined, prefix = ''): { legacy: string } | PasswordHash | null {
  if (!attrs) return null
  const key = (name: string) => (prefix ? `${prefix}${name[0].toUpperCase()}${name.slice(1)}` : name)
  const hashValue = attrs[key('hashValue')]
  if (hashValue) {
    return { algorithmName: attrs[key('algorithmName')] ?? 'SHA-512', hashValue, saltValue: attrs[key('saltValue')] ?? '', spinCount: attrs[key('spinCount')] ?? '0' }
  }
  const legacy = attrs[prefix ? `${prefix}Password` : 'password']
  return legacy ? { legacy } : null
}

/** True when `password` matches the stored hash. */
export async function verifyPassword(stored: { legacy: string } | PasswordHash, password: string): Promise<boolean> {
  if ('legacy' in stored) return legacyHash(password) === stored.legacy.toUpperCase().padStart(4, '0')
  const hash = await iteratedHash(password, fromBase64(stored.saltValue), Number(stored.spinCount) || 0, stored.algorithmName)
  return toBase64(hash) === stored.hashValue
}

/** Hash attributes for an element, under a prefix (`workbook` -> workbookAlgorithmName, …). */
export function hashAttributes(hash: PasswordHash, prefix = ''): Record<string, string> {
  const key = (name: string) => (prefix ? `${prefix}${name[0].toUpperCase()}${name.slice(1)}` : name)
  return {
    [key('algorithmName')]: hash.algorithmName,
    [key('hashValue')]: hash.hashValue,
    [key('saltValue')]: hash.saltValue,
    [key('spinCount')]: hash.spinCount,
  }
}

/** Removes every hash attribute (both kinds) under a prefix. */
export function withoutHash(attrs: Record<string, string>, prefix = ''): Record<string, string> {
  const names = ['algorithmName', 'hashValue', 'saltValue', 'spinCount', 'password'].map((name) => (prefix ? `${prefix}${name[0].toUpperCase()}${name.slice(1)}` : name))
  return Object.fromEntries(Object.entries(attrs).filter(([name]) => !names.includes(name)))
}
