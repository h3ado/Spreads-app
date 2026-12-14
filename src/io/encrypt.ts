import { writeCompoundFile } from './cfb'
import { BLOCK_INTEGRITY_KEY, BLOCK_INTEGRITY_VALUE, BLOCK_KEY, BLOCK_VERIFIER_INPUT, BLOCK_VERIFIER_VALUE, concat, fit, hash, subtle, uint32le, utf16le } from './crypto'

/**
 * Password-protected .xlsx export (Excel's File > Info > Protect Workbook > Encrypt with
 * Password): the inverse of the Agile import in src/io/crypto.ts, following [MS-OFFCRYPTO].
 *
 * - Agile encryption 4.4: AES-256-CBC, SHA-512, 100,000 rounds of password hashing,
 *   16-byte salts, a random 256-bit package key wrapped by the password key.
 * - EncryptedPackage: the package size (8 bytes) then the package encrypted in 4,096-byte
 *   segments, each with its own IV (SHA-512 of the key data salt and the segment number).
 * - dataIntegrity: a random 64-byte HMAC key and HMAC-SHA512 over the whole
 *   EncryptedPackage stream, both encrypted with the package key.
 * - The streams sit in an OLE compound file (src/io/cfb.ts) with the \x06DataSpaces storage
 *   Excel itself writes ([MS-OFFCRYPTO] 2.1/2.2.4: Version, DataSpaceMap,
 *   DataSpaceInfo/StrongEncryptionDataSpace, TransformInfo/StrongEncryptionTransform/\x06Primary).
 *
 * WebCrypto only. The password is used to derive the key and then dropped: it is never
 * stored, logged or put in a report.
 */

export const AGILE = {
  spinCount: 100_000,
  keyBits: 256,
  saltSize: 16,
  blockSize: 16,
  hashSize: 64,
  hashAlgorithm: 'SHA512',
  segment: 4096,
} as const

export interface EncryptOptions {
  /** Password hashing rounds (tests use fewer; files use Excel's 100,000). */
  spinCount?: number
  /** Random bytes (tests pass a seeded source); defaults to crypto.getRandomValues. */
  random?: (length: number) => Uint8Array
}

const ENCRYPTION_NS = 'http://schemas.microsoft.com/office/2006/encryption'
const PASSWORD_NS = 'http://schemas.microsoft.com/office/2006/keyEncryptor/password'
const CERTIFICATE_NS = 'http://schemas.microsoft.com/office/2006/keyEncryptor/certificate'

function defaultRandom(length: number): Uint8Array {
  const out = new Uint8Array(length)
  globalThis.crypto.getRandomValues(out)
  return out
}

function toBase64(bytes: Uint8Array): string {
  let binary = ''
  for (let i = 0; i < bytes.length; i += 0x8000) binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000))
  return btoa(binary)
}

/** Zero padding up to a multiple of `block`. */
function padTo(bytes: Uint8Array, block: number): Uint8Array {
  if (bytes.length % block === 0) return bytes
  const out = new Uint8Array(bytes.length + block - (bytes.length % block))
  out.set(bytes)
  return out
}

/** AES-CBC without padding: WebCrypto adds a PKCS#7 block to block-aligned input, which is dropped. */
async function aesCbcEncryptRaw(key: CryptoKey, iv: Uint8Array, data: Uint8Array): Promise<Uint8Array> {
  if (data.length % 16) throw new Error('AES input must be a multiple of 16 bytes.')
  const out = new Uint8Array(await subtle().encrypt({ name: 'AES-CBC', iv: iv as BufferSource }, key, data as BufferSource))
  return out.subarray(0, data.length)
}

const aesKey = (bytes: Uint8Array) => subtle().importKey('raw', bytes as BufferSource, 'AES-CBC', false, ['encrypt'])

// ------------------------------------------------------------------ data spaces ([MS-OFFCRYPTO] 2.1)

/** UNICODE-LP-P4: byte length, UTF-16LE text, padded to 4 bytes. */
function lpUnicode(text: string): Uint8Array {
  const body = utf16le(text)
  return concat([uint32le(body.length), body, new Uint8Array((4 - (body.length % 4)) % 4)])
}

const VERSION_1_0 = new Uint8Array([1, 0, 0, 0])

/** The \x06DataSpaces storage of an encrypted package, as Excel writes it. */
export function dataSpaceStreams(): Array<[string, Uint8Array]> {
  const version = concat([lpUnicode('Microsoft.Container.DataSpaces'), VERSION_1_0, VERSION_1_0, VERSION_1_0])
  const entryBody = concat([uint32le(1), uint32le(0), lpUnicode('EncryptedPackage'), lpUnicode('StrongEncryptionDataSpace')])
  const map = concat([uint32le(8), uint32le(1), uint32le(entryBody.length + 4), entryBody])
  const definition = concat([uint32le(8), uint32le(1), lpUnicode('StrongEncryptionTransform')])
  const transformId = lpUnicode('{FF9A3F03-56EF-4613-BDD5-5A41C1D07246}')
  const header = concat([uint32le(8 + transformId.length), uint32le(1), transformId, lpUnicode('Microsoft.Container.EncryptionTransform'), VERSION_1_0, VERSION_1_0, VERSION_1_0])
  // EncryptionTransformInfo: empty UTF-8-LP-P4 name, block size 0, cipher mode 0, reserved 4.
  const primary = concat([header, uint32le(0), uint32le(0), uint32le(0), uint32le(4)])
  return [
    ['\u0006DataSpaces/Version', version],
    ['\u0006DataSpaces/DataSpaceMap', map],
    ['\u0006DataSpaces/DataSpaceInfo/StrongEncryptionDataSpace', definition],
    ['\u0006DataSpaces/TransformInfo/StrongEncryptionTransform/\u0006Primary', primary],
  ]
}

// ------------------------------------------------------------------ encryption

/**
 * Encrypts an .xlsx package (zip bytes) with a password into the compound file Excel
 * opens with its password prompt.
 */
export async function encryptPackage(plain: Uint8Array, password: string, options: EncryptOptions = {}): Promise<Uint8Array> {
  if (!password) throw new Error('A password is needed to encrypt the workbook.')
  // Excel's limit for "Encrypt with Password".
  if (password.length > 255) throw new Error('Passwords can be at most 255 characters.')
  const random = options.random ?? defaultRandom
  const spinCount = options.spinCount ?? AGILE.spinCount
  const algorithm = 'SHA-512'
  const keyBytes = AGILE.keyBits / 8

  const packageKey = random(keyBytes)
  const keyDataSalt = random(AGILE.saltSize)
  const passwordSalt = random(AGILE.saltSize)
  const verifierInput = random(AGILE.saltSize)
  const hmacKey = random(AGILE.hashSize)

  // Password key: H0 = H(salt + password), Hn = H(n + Hn-1), then one hash per block key.
  let h = await hash(algorithm, passwordSalt, utf16le(password))
  for (let i = 0; i < spinCount; i++) h = await hash(algorithm, uint32le(i), h)
  const derive = async (block: Uint8Array) => aesKey(fit(await hash(algorithm, h, block), keyBytes))
  const passwordIv = fit(passwordSalt, AGILE.blockSize)
  const encryptedVerifierHashInput = await aesCbcEncryptRaw(await derive(BLOCK_VERIFIER_INPUT), passwordIv, padTo(verifierInput, AGILE.blockSize))
  const encryptedVerifierHashValue = await aesCbcEncryptRaw(await derive(BLOCK_VERIFIER_VALUE), passwordIv, padTo(await hash(algorithm, verifierInput), AGILE.blockSize))
  const encryptedKeyValue = await aesCbcEncryptRaw(await derive(BLOCK_KEY), passwordIv, padTo(packageKey, AGILE.blockSize))

  // The package, segment by segment.
  const key = await aesKey(packageKey)
  const size = new Uint8Array(8)
  new DataView(size.buffer).setBigUint64(0, BigInt(plain.length), true)
  const segments: Uint8Array[] = [size]
  for (let i = 0, at = 0; at < plain.length; i++, at += AGILE.segment) {
    const iv = fit(await hash(algorithm, keyDataSalt, uint32le(i)), AGILE.blockSize)
    segments.push(await aesCbcEncryptRaw(key, iv, padTo(plain.subarray(at, Math.min(plain.length, at + AGILE.segment)), AGILE.blockSize)))
  }
  const encryptedPackage = concat(segments)

  // Data integrity: HMAC over the whole EncryptedPackage stream.
  const hmac = await subtle().importKey('raw', hmacKey as BufferSource, { name: 'HMAC', hash: algorithm }, false, ['sign'])
  const hmacValue = new Uint8Array(await subtle().sign('HMAC', hmac, encryptedPackage as BufferSource))
  const encryptedHmacKey = await aesCbcEncryptRaw(key, fit(await hash(algorithm, keyDataSalt, BLOCK_INTEGRITY_KEY), AGILE.blockSize), padTo(hmacKey, AGILE.blockSize))
  const encryptedHmacValue = await aesCbcEncryptRaw(key, fit(await hash(algorithm, keyDataSalt, BLOCK_INTEGRITY_VALUE), AGILE.blockSize), padTo(hmacValue, AGILE.blockSize))

  const common = `saltSize="${AGILE.saltSize}" blockSize="${AGILE.blockSize}" keyBits="${AGILE.keyBits}" hashSize="${AGILE.hashSize}" cipherAlgorithm="AES" cipherChaining="ChainingModeCBC" hashAlgorithm="${AGILE.hashAlgorithm}"`
  const descriptor = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    + `<encryption xmlns="${ENCRYPTION_NS}" xmlns:p="${PASSWORD_NS}" xmlns:c="${CERTIFICATE_NS}">`
    + `<keyData ${common} saltValue="${toBase64(keyDataSalt)}"/>`
    + `<dataIntegrity encryptedHmacKey="${toBase64(encryptedHmacKey)}" encryptedHmacValue="${toBase64(encryptedHmacValue)}"/>`
    + `<keyEncryptors><keyEncryptor uri="${PASSWORD_NS}"><p:encryptedKey spinCount="${spinCount}" ${common} saltValue="${toBase64(passwordSalt)}" encryptedVerifierHashInput="${toBase64(encryptedVerifierHashInput)}" encryptedVerifierHashValue="${toBase64(encryptedVerifierHashValue)}" encryptedKeyValue="${toBase64(encryptedKeyValue)}"/></keyEncryptor></keyEncryptors>`
    + '</encryption>'
  // EncryptionInfo: version 4.4 (Agile), reserved 0x40, then the XML descriptor.
  const encryptionInfo = concat([new Uint8Array([4, 0, 4, 0]), uint32le(0x40), new TextEncoder().encode(descriptor)])

  return writeCompoundFile([
    ...dataSpaceStreams(),
    ['EncryptionInfo', encryptionInfo],
    ['EncryptedPackage', encryptedPackage],
  ])
}

/** A rough password strength for the export dialog's hint (never stored, never sent). */
export function passwordStrength(password: string): { score: 0 | 1 | 2 | 3; label: string } {
  if (!password) return { score: 0, label: '' }
  const classes = [/[a-z]/, /[A-Z]/, /[0-9]/, /[^A-Za-z0-9]/].filter((re) => re.test(password)).length
  const length = [...password].length
  if (length < 8 || (length < 12 && classes < 2)) return { score: 1, label: 'Weak: use at least 12 characters, or mix letters, digits and symbols' }
  if (length < 12 && classes < 3) return { score: 2, label: 'Fair: longer, or more kinds of characters, is stronger' }
  if (length >= 16 || classes >= 3) return { score: 3, label: 'Strong' }
  return { score: 2, label: 'Fair: longer, or more kinds of characters, is stronger' }
}
