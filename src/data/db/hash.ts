/**
 * A fingerprint of an imported file, stored with the table so that "re-link file"
 * can tell whether the user picked the same file again.
 *
 * WebCrypto cannot hash a stream, and a 1 GB file must not be read into memory, so
 * files up to 64 MB are hashed whole and larger ones by their size plus three 4 MB
 * samples (start, middle, end). The prefix says which, so the two never compare equal.
 */
const FULL_LIMIT = 64 * 1024 * 1024
const SAMPLE = 4 * 1024 * 1024

function hex(buffer: ArrayBuffer): string {
  return [...new Uint8Array(buffer)].map((byte) => byte.toString(16).padStart(2, '0')).join('')
}

export async function fingerprint(file: Blob): Promise<string> {
  if (file.size <= FULL_LIMIT) {
    return `sha256:${hex(await crypto.subtle.digest('SHA-256', await file.arrayBuffer()))}`
  }
  const middle = Math.floor(file.size / 2) - SAMPLE / 2
  const parts = await Promise.all([
    file.slice(0, SAMPLE).arrayBuffer(),
    file.slice(middle, middle + SAMPLE).arrayBuffer(),
    file.slice(file.size - SAMPLE).arrayBuffer(),
  ])
  const size = new TextEncoder().encode(`size:${file.size};`)
  const all = new Uint8Array(size.length + parts.reduce((sum, part) => sum + part.byteLength, 0))
  all.set(size, 0)
  let offset = size.length
  for (const part of parts) {
    all.set(new Uint8Array(part), offset)
    offset += part.byteLength
  }
  return `sampled-sha256:${hex(await crypto.subtle.digest('SHA-256', all))}`
}
