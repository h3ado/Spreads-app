/**
 * Signed plugin packages (installing from a file). A package may carry
 *
 *   "signature": { "alg": "Ed25519", "keyId": "<16 hex>", "value": "<base64, 64 bytes>" }
 *
 * over the bytes of `SIGNATURE_CONTEXT + canonicalJson(package without "signature")` (keys sorted,
 * no spaces, so formatting does not matter but every field, known or not, is covered). It is
 * "Verified" only when the key is in the app's trusted-publisher list (trusted-keys.ts) and the
 * signature checks out with WebCrypto Ed25519; a package without a signature, with an unknown
 * key, or in a browser without Ed25519 is "Unverified" (installable after an extra
 * confirmation); a signature from a trusted key that does NOT verify means the file was changed
 * after signing, and it is refused.
 *
 * `keyId` is the first 16 hex digits of the SHA-256 of the raw 32-byte public key.
 */

export const SIGNATURE_CONTEXT = 'spreadsheet-app-plugin-signature-v1\n'

export interface TrustedPublisher {
  /** Shown to the user: "Signed by …". */
  name: string
  /** Raw Ed25519 public key, base64 (32 bytes). */
  publicKey: string
}

export type SignatureStatus =
  | { status: 'verified'; publisher: string }
  | { status: 'unverified'; reason: string }
  | { status: 'invalid'; reason: string }

/** JSON with object keys sorted at every level and no whitespace. */
export function canonicalJson(value: unknown): string {
  if (value === null || typeof value !== 'object') {
    const text = JSON.stringify(value)
    if (text === undefined) throw new Error('Only plain JSON values can be signed.')
    return text
  }
  if (Array.isArray(value)) return `[${value.map(canonicalJson).join(',')}]`
  const record = value as Record<string, unknown>
  return `{${Object.keys(record).sort().filter((k) => record[k] !== undefined).map((k) => `${JSON.stringify(k)}:${canonicalJson(record[k])}`).join(',')}}`
}

/** The exact bytes a package's signature covers. */
export function signedBytes(pkg: Record<string, unknown>): Uint8Array {
  const { signature: _signature, ...rest } = pkg
  void _signature
  return new TextEncoder().encode(SIGNATURE_CONTEXT + canonicalJson(rest))
}

export function base64ToBytes(text: string): Uint8Array | null {
  if (typeof text !== 'string' || text.length > 200 || !/^[A-Za-z0-9+/]*={0,2}$/.test(text)) return null
  try {
    const binary = atob(text)
    return Uint8Array.from(binary, (c) => c.charCodeAt(0))
  } catch {
    return null
  }
}

export function bytesToBase64(bytes: Uint8Array): string {
  let binary = ''
  for (const b of bytes) binary += String.fromCharCode(b)
  return btoa(binary)
}

export async function keyIdOf(publicKey: Uint8Array, subtle: SubtleCrypto = globalThis.crypto.subtle): Promise<string> {
  const digest = new Uint8Array(await subtle.digest('SHA-256', publicKey.slice().buffer))
  return [...digest.slice(0, 8)].map((b) => b.toString(16).padStart(2, '0')).join('')
}

/** Whether this browser's WebCrypto can verify Ed25519 (Chrome 137+, Safari 17+, Firefox 129+). */
export async function ed25519Supported(subtle: SubtleCrypto | undefined = globalThis.crypto?.subtle): Promise<boolean> {
  if (!subtle) return false
  try {
    // Any 32 bytes import as a raw Ed25519 public key where the algorithm exists.
    await subtle.importKey('raw', new Uint8Array(32).fill(1), { name: 'Ed25519' }, false, ['verify'])
    return true
  } catch {
    return false
  }
}

/**
 * Checks a parsed package's signature against the trusted publishers. Never throws.
 */
export async function verifyPackageSignature(pkg: unknown, trusted: readonly TrustedPublisher[], subtle: SubtleCrypto | undefined = globalThis.crypto?.subtle): Promise<SignatureStatus> {
  if (typeof pkg !== 'object' || pkg === null || Array.isArray(pkg)) return { status: 'unverified', reason: 'Not a plugin package.' }
  const sig = (pkg as Record<string, unknown>).signature
  if (sig === undefined) return { status: 'unverified', reason: 'The package is not signed.' }
  if (typeof sig !== 'object' || sig === null || Array.isArray(sig)) return { status: 'invalid', reason: 'The signature is not in the expected form.' }
  const { alg, keyId, value } = sig as Record<string, unknown>
  if (alg !== 'Ed25519') return { status: 'unverified', reason: 'The package is signed with an algorithm this app does not check.' }
  if (typeof keyId !== 'string' || !/^[0-9a-f]{16}$/.test(keyId)) return { status: 'invalid', reason: 'The signature names no valid key.' }
  const signature = typeof value === 'string' ? base64ToBytes(value) : null
  if (!signature || signature.length !== 64) return { status: 'invalid', reason: 'The signature is not 64 bytes of base64.' }
  if (!subtle || !(await ed25519Supported(subtle))) return { status: 'unverified', reason: 'This browser cannot check Ed25519 signatures.' }
  for (const publisher of trusted) {
    const raw = base64ToBytes(publisher.publicKey)
    if (!raw || raw.length !== 32 || (await keyIdOf(raw, subtle)) !== keyId) continue
    try {
      const key = await subtle.importKey('raw', raw.slice().buffer, { name: 'Ed25519' }, false, ['verify'])
      const ok = await subtle.verify({ name: 'Ed25519' }, key, signature.slice().buffer, signedBytes(pkg as Record<string, unknown>).slice().buffer)
      return ok ? { status: 'verified', publisher: publisher.name } : { status: 'invalid', reason: `The signature from ${publisher.name} does not match this file: it was changed after it was signed.` }
    } catch {
      return { status: 'invalid', reason: 'The signature could not be checked.' }
    }
  }
  return { status: 'unverified', reason: 'The package is signed with a key this app does not trust.' }
}
