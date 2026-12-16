/**
 * End-to-end encryption for internet collaboration (the relay, server/relay/, sees only
 * what this module produces). WebCrypto only, nothing from a package.
 *
 * Room key: 32 random bytes made in the sharer's browser, carried only in the link's
 * #fragment (browsers never send a fragment to any server). Two keys are derived from it
 * with HKDF-SHA-256 so one secret never serves two algorithms:
 *   - `enc`  AES-256-GCM for every message and snapshot;
 *   - `mac`  HMAC-SHA-256 for values the relay must compare without learning them
 *            (the per-change dedupe key, the replica content hash).
 *
 * Every sealed value gets a fresh random 96-bit IV and associated data binding it to its
 * room, its kind and its sequence number ("sa-relay-v1|room|op|42"). The relay can neither
 * read, alter nor move a message to another room, kind or position without the GCM tag
 * failing; the receiver also checks that sequence numbers only go up (src/collab/relay/adapter.ts).
 *
 * Optional passphrase: the room key in the link can be wrapped with a key from PBKDF2-SHA-256
 * (600,000 iterations, 16-byte salt), so a leaked link alone opens nothing.
 */

export const PBKDF2_ITERATIONS = 600_000
const VERSION = 'sa-relay-v1'
const WRAP_VERSION = 1
const encoder = new TextEncoder()
const decoder = new TextDecoder()

export class RelayCryptoError extends Error {}

export interface RoomKeys {
  enc: CryptoKey
  mac: CryptoKey
}

/** Kinds of sealed values; part of the associated data. */
export type SealKind = 'op' | 'snapshot' | 'eph'

const subtle = () => {
  const s = globalThis.crypto?.subtle
  if (!s) throw new RelayCryptoError('This browser has no WebCrypto (it needs https or localhost).')
  return s
}

// ------------------------------------------------------------------ base64url

export function toBase64Url(bytes: Uint8Array): string {
  let binary = ''
  for (let i = 0; i < bytes.length; i += 0x8000) binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
  return btoa(binary).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '')
}

export function fromBase64Url(text: string): Uint8Array {
  if (!/^[A-Za-z0-9_-]*$/.test(text)) throw new RelayCryptoError('Not base64url.')
  const b64 = text.replace(/-/g, '+').replace(/_/g, '/') + '==='.slice((text.length + 3) % 4)
  const binary = atob(b64)
  const out = new Uint8Array(binary.length)
  for (let i = 0; i < binary.length; i++) out[i] = binary.charCodeAt(i)
  return out
}

const buffer = (bytes: Uint8Array): ArrayBuffer => bytes.slice().buffer as ArrayBuffer

// ------------------------------------------------------------------ keys

/** A new random 256-bit room key. */
export function newRoomKey(): Uint8Array {
  return globalThis.crypto.getRandomValues(new Uint8Array(32))
}

export async function deriveKeys(raw: Uint8Array): Promise<RoomKeys> {
  if (raw.length !== 32) throw new RelayCryptoError('A room key is 32 bytes.')
  const base = await subtle().importKey('raw', buffer(raw), 'HKDF', false, ['deriveKey'])
  const salt = encoder.encode(VERSION)
  const enc = await subtle().deriveKey({ name: 'HKDF', hash: 'SHA-256', salt, info: encoder.encode('enc') }, base, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt'])
  const mac = await subtle().deriveKey({ name: 'HKDF', hash: 'SHA-256', salt, info: encoder.encode('mac') }, base, { name: 'HMAC', hash: 'SHA-256', length: 256 }, false, ['sign'])
  return { enc, mac }
}

/** Associated data: binds a sealed value to its room, kind and position. */
export function associatedData(room: string, kind: SealKind, seq: number | string): Uint8Array {
  return encoder.encode(`${VERSION}|${room}|${kind}|${seq}`)
}

/** Encrypts a JSON value: base64url(IV ‖ ciphertext+tag). */
export async function seal(keys: RoomKeys, value: unknown, room: string, kind: SealKind, seq: number | string): Promise<string> {
  const iv = globalThis.crypto.getRandomValues(new Uint8Array(12))
  const plain = encoder.encode(JSON.stringify(value))
  const ct = new Uint8Array(await subtle().encrypt({ name: 'AES-GCM', iv, additionalData: buffer(associatedData(room, kind, seq)), tagLength: 128 }, keys.enc, plain))
  const out = new Uint8Array(iv.length + ct.length)
  out.set(iv)
  out.set(ct, iv.length)
  return toBase64Url(out)
}

/** Decrypts and parses; throws RelayCryptoError when the tag, room, kind or position does not match. */
export async function open<T = unknown>(keys: RoomKeys, sealed: string, room: string, kind: SealKind, seq: number | string): Promise<T> {
  let bytes: Uint8Array
  try {
    bytes = fromBase64Url(sealed)
  } catch {
    throw new RelayCryptoError('Malformed ciphertext.')
  }
  if (bytes.length < 12 + 16) throw new RelayCryptoError('Malformed ciphertext.')
  let plain: ArrayBuffer
  try {
    plain = await subtle().decrypt({ name: 'AES-GCM', iv: buffer(bytes.subarray(0, 12)), additionalData: buffer(associatedData(room, kind, seq)), tagLength: 128 }, keys.enc, buffer(bytes.subarray(12)))
  } catch {
    throw new RelayCryptoError('A message failed its integrity check (wrong key, or changed on the way).')
  }
  try {
    return JSON.parse(decoder.decode(plain)) as T
  } catch {
    throw new RelayCryptoError('A message did not decode.')
  }
}

/** A keyed tag (128 bits, base64url) the relay can compare without learning `text`. */
export async function tag(keys: RoomKeys, text: string): Promise<string> {
  const sig = new Uint8Array(await subtle().sign('HMAC', keys.mac, encoder.encode(text)))
  return toBase64Url(sig.subarray(0, 16))
}

// ------------------------------------------------------------------ passphrase

async function passphraseKey(passphrase: string, salt: Uint8Array, iterations: number): Promise<CryptoKey> {
  const base = await subtle().importKey('raw', encoder.encode(passphrase.normalize('NFC')), 'PBKDF2', false, ['deriveKey'])
  return subtle().deriveKey({ name: 'PBKDF2', hash: 'SHA-256', salt: buffer(salt), iterations }, base, { name: 'AES-GCM', length: 256 }, false, ['encrypt', 'decrypt'])
}

/**
 * Wraps the room key with a passphrase: base64url(version ‖ iterations(4) ‖ salt(16) ‖ IV(12) ‖ ciphertext+tag).
 */
export async function wrapRoomKey(raw: Uint8Array, passphrase: string): Promise<string> {
  const iterations = PBKDF2_ITERATIONS
  if (!passphrase) throw new RelayCryptoError('Enter a passphrase.')
  const salt = globalThis.crypto.getRandomValues(new Uint8Array(16))
  const iv = globalThis.crypto.getRandomValues(new Uint8Array(12))
  const key = await passphraseKey(passphrase, salt, iterations)
  const header = new Uint8Array(5)
  header[0] = WRAP_VERSION
  new DataView(header.buffer).setUint32(1, iterations)
  const ct = new Uint8Array(await subtle().encrypt({ name: 'AES-GCM', iv, additionalData: buffer(header) }, key, buffer(raw)))
  const out = new Uint8Array(header.length + salt.length + iv.length + ct.length)
  out.set(header)
  out.set(salt, 5)
  out.set(iv, 21)
  out.set(ct, 33)
  return toBase64Url(out)
}

/** Unwraps a passphrase-wrapped room key; throws RelayCryptoError on a wrong passphrase. */
export async function unwrapRoomKey(wrapped: string, passphrase: string): Promise<Uint8Array> {
  const bytes = fromBase64Url(wrapped)
  if (bytes.length < 33 + 16 || bytes[0] !== WRAP_VERSION) throw new RelayCryptoError('The protected key in this link is damaged.')
  const iterations = new DataView(bytes.buffer, bytes.byteOffset).getUint32(1)
  // Refuse counts below the minimum (a weakened link) and silly ones that would hang the tab.
  if (iterations < PBKDF2_ITERATIONS || iterations > 10_000_000) throw new RelayCryptoError('The protected key in this link is damaged.')
  const key = await passphraseKey(passphrase, bytes.subarray(5, 21), iterations)
  try {
    const raw = new Uint8Array(await subtle().decrypt({ name: 'AES-GCM', iv: buffer(bytes.subarray(21, 33)), additionalData: buffer(bytes.subarray(0, 5)) }, key, buffer(bytes.subarray(33))))
    if (raw.length !== 32) throw new Error('length')
    return raw
  } catch {
    throw new RelayCryptoError('Wrong passphrase.')
  }
}
