/**
 * MS-OVBA section 2.4.1: the run-length compression VBA uses for the `dir`
 * stream and for module source text. Both directions follow the spec's
 * pseudocode, so compressing the spec's examples (section 3.2) reproduces
 * the published bytes exactly.
 *
 * Also MS-OVBA 2.4.3, the reversible "data encryption" that obfuscates the
 * protection fields (CMG/DPB/GC) of the PROJECT stream.
 *
 * Pure code: used on the UI thread, in tests and by the Excel check script.
 */

const CHUNK = 4096

/** BitCount of a copy token at `difference` bytes into the decompressed chunk (CopyToken Help). */
function bitCount(difference: number): number {
  let bits = 0
  while ((1 << bits) < difference) bits++
  return Math.max(bits, 4)
}

/**
 * Decompresses a CompressedContainer (signature byte 0x01, then chunks). The bytes are untrusted:
 * every read is bounds-checked and the output stops with an error past `maxOutput` bytes.
 */
export function decompress(data: Uint8Array, start = 0, maxOutput = Number.POSITIVE_INFINITY): Uint8Array {
  if (start < 0 || start >= data.length || data[start] !== 0x01) throw new Error('Not a VBA compressed container (signature byte is not 0x01).')
  const tooBig = () => new Error(`The VBA source is larger than ${Math.round(maxOutput / 1024 / 1024)} MB; it is not read.`)
  const out: number[] = []
  let pos = start + 1
  while (pos + 1 < data.length) {
    const header = data[pos] | (data[pos + 1] << 8)
    const size = (header & 0x0fff) + 3
    const compressed = (header & 0x8000) !== 0
    if (((header >> 12) & 0x07) !== 0b011) throw new Error('Damaged VBA compressed chunk (bad chunk signature).')
    const chunkEnd = Math.min(pos + size, data.length)
    const chunkStart = out.length
    pos += 2
    if (!compressed) {
      if (out.length + CHUNK > maxOutput) throw tooBig()
      for (let i = 0; i < CHUNK && pos < data.length; i++) out.push(data[pos++])
      continue
    }
    while (pos < chunkEnd) {
      const flags = data[pos++]
      for (let bit = 0; bit < 8 && pos < chunkEnd; bit++) {
        if (((flags >> bit) & 1) === 0) {
          if (out.length >= maxOutput) throw tooBig()
          out.push(data[pos++])
          continue
        }
        if (pos + 1 >= data.length) throw new Error('Damaged VBA compressed chunk (truncated copy token).')
        const token = data[pos] | (data[pos + 1] << 8)
        pos += 2
        const bits = bitCount(out.length - chunkStart)
        const lengthMask = 0xffff >> bits
        const length = (token & lengthMask) + 3
        const offset = ((token & ~lengthMask & 0xffff) >> (16 - bits)) + 1
        const from = out.length - offset
        if (from < chunkStart) throw new Error('Damaged VBA compressed chunk (copy before chunk start).')
        if (out.length + length > maxOutput) throw tooBig()
        for (let i = 0; i < length; i++) out.push(out[from + i])
      }
    }
    pos = chunkEnd
  }
  return Uint8Array.from(out)
}

/** Compresses bytes into a CompressedContainer, as MS-OVBA 2.4.1.3.6 specifies. */
export function compress(data: Uint8Array): Uint8Array {
  const out: number[] = [0x01]
  let current = 0
  const end = data.length
  while (current < end) {
    const chunkStart = out.length
    const decompressedChunkStart = current
    const compressedEnd = chunkStart + 4098
    out.push(0, 0)
    const decompressedEnd = Math.min(decompressedChunkStart + CHUNK, end)
    while (current < decompressedEnd && out.length < compressedEnd) {
      const flagIndex = out.length
      let flags = 0
      out.push(0)
      for (let index = 0; index < 8; index++) {
        if (!(current < decompressedEnd && out.length < compressedEnd)) continue
        // Matching (2.4.1.3.19.4): the longest earlier sequence in this chunk, nearest first on ties.
        let bestLength = 0
        let bestCandidate = 0
        for (let candidate = current - 1; candidate >= decompressedChunkStart; candidate--) {
          let length = 0
          let c = candidate
          let d = current
          while (d < decompressedEnd && data[d] === data[c]) {
            length++
            c++
            d++
          }
          if (length > bestLength) {
            bestLength = length
            bestCandidate = candidate
          }
        }
        if (bestLength >= 3) {
          const bits = bitCount(current - decompressedChunkStart)
          const maximum = (0xffff >> bits) + 3
          const length = Math.min(bestLength, maximum)
          const offset = current - bestCandidate
          if (out.length + 1 < compressedEnd) {
            const token = ((offset - 1) << (16 - bits)) | (length - 3)
            out.push(token & 0xff, (token >> 8) & 0xff)
            flags |= 1 << index
            current += length
          } else {
            out.length = Math.min(out.length, compressedEnd)
            while (out.length < compressedEnd) out.push(0)
          }
        } else if (out.length < compressedEnd) {
          out.push(data[current++])
        } else {
          while (out.length < compressedEnd) out.push(0)
        }
      }
      out[flagIndex] = flags
    }
    let compressedFlag = 1
    if (current < decompressedEnd) {
      // Compressing a RawChunk (2.4.1.3.10): the chunk is stored as is, padded to 4096 bytes.
      out.length = chunkStart + 2
      current = decompressedChunkStart
      let pad = CHUNK
      for (; current < decompressedEnd; current++, pad--) out.push(data[current])
      for (; pad > 0; pad--) out.push(0)
      compressedFlag = 0
    }
    const size = out.length - chunkStart
    const header = (((size - 3) & 0x0fff) | 0x3000 | (compressedFlag << 15)) & 0xffff
    out[chunkStart] = header & 0xff
    out[chunkStart + 1] = header >> 8
  }
  return Uint8Array.from(out)
}

// ------------------------------------------------------------------ data encryption (2.4.3)

/** ProjKey: the byte sum of the project CLSID text, e.g. "{917DED54-440B-4FD1-A5C1-74ACF261E600}". */
export function projectKey(projectClsid: string): number {
  let key = 0
  for (let i = 0; i < projectClsid.length; i++) key = (key + projectClsid.charCodeAt(i)) & 0xff
  return key
}

/** Encrypts `data` as an Encrypted Data Structure; returns the hex text used in the PROJECT stream. */
export function encryptData(data: Uint8Array, projectClsid: string, seed: number, ignoredFill = 0x07): string {
  const out: number[] = []
  const version = 2
  const projKey = projectKey(projectClsid)
  out.push(seed & 0xff)
  const versionEnc = (seed ^ version) & 0xff
  const projKeyEnc = (seed ^ projKey) & 0xff
  out.push(versionEnc, projKeyEnc)
  let unencrypted1 = projKey
  let encrypted1 = projKeyEnc
  let encrypted2 = versionEnc
  const push = (byte: number) => {
    const enc = (byte ^ ((encrypted2 + unencrypted1) & 0xff)) & 0xff
    out.push(enc)
    encrypted2 = encrypted1
    encrypted1 = enc
    unencrypted1 = byte
  }
  const ignoredLength = (seed & 6) / 2
  for (let i = 0; i < ignoredLength; i++) push(ignoredFill)
  const length = data.length
  for (let i = 0; i < 4; i++) push((length >>> (8 * i)) & 0xff)
  for (const byte of data) push(byte)
  return out.map((b) => b.toString(16).toUpperCase().padStart(2, '0')).join('')
}

/** Decrypts the hex text of an Encrypted Data Structure. */
export function decryptData(hex: string): { version: number; projKey: number; data: Uint8Array } {
  const bytes = (hex.match(/[0-9a-fA-F]{2}/g) ?? []).map((h) => parseInt(h, 16))
  if (bytes.length < 7) throw new Error('Encrypted data is too short.')
  const seed = bytes[0]
  const versionEnc = bytes[1]
  const projKeyEnc = bytes[2]
  const version = seed ^ versionEnc
  const projKey = seed ^ projKeyEnc
  let unencrypted1 = projKey
  let encrypted1 = projKeyEnc
  let encrypted2 = versionEnc
  let pos = 3
  const next = () => {
    const enc = bytes[pos++]
    const byte = (enc ^ ((encrypted2 + unencrypted1) & 0xff)) & 0xff
    encrypted2 = encrypted1
    encrypted1 = enc
    unencrypted1 = byte
    return byte
  }
  const ignoredLength = (seed & 6) / 2
  for (let i = 0; i < ignoredLength; i++) next()
  let length = 0
  for (let i = 0; i < 4; i++) length |= next() << (8 * i)
  const data = new Uint8Array(length)
  for (let i = 0; i < length && pos < bytes.length; i++) data[i] = next()
  return { version, projKey, data }
}
