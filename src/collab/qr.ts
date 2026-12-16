/**
 * A small QR code encoder (ISO/IEC 18004) for share links: byte mode, error
 * correction level M, versions 1–13 (up to 331 bytes: a URL with a share token, or an
 * internet link with its relay, room, token and passphrase-wrapped key). No dependency. `qrSvg` draws it as an SVG path.
 */

/** Data codewords per block and block counts at level M, versions 1–13: [ecPerBlock, [count, dataPerBlock], ...]. */
const BLOCKS_M: Array<[number, Array<[number, number]>]> = [
  [10, [[1, 16]]],
  [16, [[1, 28]]],
  [26, [[1, 44]]],
  [18, [[2, 32]]],
  [24, [[2, 43]]],
  [16, [[4, 27]]],
  [18, [[4, 31]]],
  [22, [[2, 38], [2, 39]]],
  [22, [[3, 36], [2, 37]]],
  [26, [[4, 43], [1, 44]]],
  [30, [[1, 50], [4, 51]]],
  [22, [[6, 36], [2, 37]]],
  [22, [[8, 37], [1, 38]]],
]
const MAX_VERSION = BLOCKS_M.length

const ALIGNMENT: number[][] = [[], [6, 18], [6, 22], [6, 26], [6, 30], [6, 34], [6, 22, 38], [6, 24, 42], [6, 26, 46], [6, 28, 50], [6, 30, 54], [6, 32, 58], [6, 34, 62]]

/** Multiplication in GF(2^8) with the QR polynomial 0x11D. */
export function gfMul(x: number, y: number): number {
  let z = 0
  for (let i = 7; i >= 0; i--) {
    z = (z << 1) ^ ((z >>> 7) * 0x11d)
    z ^= ((y >>> i) & 1) * x
  }
  return z & 0xff
}

/** Reed–Solomon error correction codewords for `data`. */
export function reedSolomon(data: number[], degree: number): number[] {
  // Generator polynomial (x - 2^0)(x - 2^1)…, highest coefficient dropped.
  const divisor = new Array<number>(degree).fill(0)
  divisor[degree - 1] = 1
  let root = 1
  for (let i = 0; i < degree; i++) {
    for (let j = 0; j < degree; j++) {
      divisor[j] = gfMul(divisor[j], root)
      if (j + 1 < degree) divisor[j] ^= divisor[j + 1]
    }
    root = gfMul(root, 0x02)
  }
  const result = new Array<number>(degree).fill(0)
  for (const byte of data) {
    const factor = byte ^ (result.shift() as number)
    result.push(0)
    for (let i = 0; i < degree; i++) result[i] ^= gfMul(divisor[i], factor)
  }
  return result
}

/** The 15 format bits for level M (bits 00) and a mask, BCH-coded and masked with 0x5412. */
export function formatBits(mask: number): number {
  const data = (0 << 3) | mask
  let rem = data
  for (let i = 0; i < 10; i++) rem = (rem << 1) ^ ((rem >>> 9) * 0x537)
  return ((data << 10) | rem) ^ 0x5412
}

function versionBits(version: number): number {
  let rem = version
  for (let i = 0; i < 12; i++) rem = (rem << 1) ^ ((rem >>> 11) * 0x1f25)
  return (version << 12) | rem
}

const MASKS: Array<(x: number, y: number) => boolean> = [
  (x, y) => (x + y) % 2 === 0,
  (_x, y) => y % 2 === 0,
  (x) => x % 3 === 0,
  (x, y) => (x + y) % 3 === 0,
  (x, y) => (Math.floor(x / 3) + Math.floor(y / 2)) % 2 === 0,
  (x, y) => ((x * y) % 2) + ((x * y) % 3) === 0,
  (x, y) => (((x * y) % 2) + ((x * y) % 3)) % 2 === 0,
  (x, y) => (((x + y) % 2) + ((x * y) % 3)) % 2 === 0,
]

/** Data codewords (with padding) then interleaved error correction, for `bytes` in byte mode. */
export function codewords(bytes: Uint8Array, version: number): number[] {
  const [ecPerBlock, groups] = BLOCKS_M[version - 1]
  const capacity = groups.reduce((sum, [count, size]) => sum + count * size, 0)
  const bits: number[] = []
  const put = (value: number, length: number) => {
    for (let i = length - 1; i >= 0; i--) bits.push((value >>> i) & 1)
  }
  put(0b0100, 4)
  put(bytes.length, version < 10 ? 8 : 16)
  for (const byte of bytes) put(byte, 8)
  put(0, Math.min(4, capacity * 8 - bits.length))
  while (bits.length % 8) bits.push(0)
  const data: number[] = []
  for (let i = 0; i < bits.length; i += 8) data.push(bits.slice(i, i + 8).reduce((acc, bit) => (acc << 1) | bit, 0))
  for (let pad = 0xec; data.length < capacity; pad ^= 0xec ^ 0x11) data.push(pad)

  const blocks: number[][] = []
  let offset = 0
  for (const [count, size] of groups) {
    for (let i = 0; i < count; i++) {
      blocks.push(data.slice(offset, offset + size))
      offset += size
    }
  }
  const ecc = blocks.map((block) => reedSolomon(block, ecPerBlock))
  const out: number[] = []
  const longest = Math.max(...blocks.map((block) => block.length))
  for (let i = 0; i < longest; i++) for (const block of blocks) if (i < block.length) out.push(block[i])
  for (let i = 0; i < ecPerBlock; i++) for (const block of ecc) out.push(block[i])
  return out
}

/** The smallest version (1–13) that holds `length` bytes at level M, or null. */
export function versionFor(length: number): number | null {
  for (let version = 1; version <= MAX_VERSION; version++) {
    const capacity = BLOCKS_M[version - 1][1].reduce((sum, [count, size]) => sum + count * size, 0)
    if (4 + (version < 10 ? 8 : 16) + length * 8 <= capacity * 8) return version
  }
  return null
}

/** A QR code as a square of modules (true = dark), or null when the text is too long. */
export function encodeQr(text: string): boolean[][] | null {
  const bytes = new TextEncoder().encode(text)
  const version = versionFor(bytes.length)
  if (!version) return null
  const size = version * 4 + 17
  const modules = Array.from({ length: size }, () => new Array<boolean>(size).fill(false))
  const fixed = Array.from({ length: size }, () => new Array<boolean>(size).fill(false))
  const set = (x: number, y: number, dark: boolean) => {
    modules[y][x] = dark
    fixed[y][x] = true
  }

  for (let i = 0; i < size; i++) {
    set(6, i, i % 2 === 0)
    set(i, 6, i % 2 === 0)
  }
  for (const [cx, cy] of [[3, 3], [size - 4, 3], [3, size - 4]]) {
    for (let dy = -4; dy <= 4; dy++) {
      for (let dx = -4; dx <= 4; dx++) {
        const x = cx + dx
        const y = cy + dy
        if (x < 0 || y < 0 || x >= size || y >= size) continue
        const distance = Math.max(Math.abs(dx), Math.abs(dy))
        set(x, y, distance !== 2 && distance !== 4)
      }
    }
  }
  const centres = ALIGNMENT[version - 1]
  const last = centres.length - 1
  for (let i = 0; i < centres.length; i++) {
    for (let j = 0; j < centres.length; j++) {
      if ((i === 0 && j === 0) || (i === 0 && j === last) || (i === last && j === 0)) continue
      for (let dy = -2; dy <= 2; dy++) for (let dx = -2; dx <= 2; dx++) set(centres[i] + dx, centres[j] + dy, Math.max(Math.abs(dx), Math.abs(dy)) !== 1)
    }
  }
  const drawFormat = (mask: number) => {
    const bits = formatBits(mask)
    const bit = (i: number) => ((bits >>> i) & 1) === 1
    for (let i = 0; i <= 5; i++) set(8, i, bit(i))
    set(8, 7, bit(6))
    set(8, 8, bit(7))
    set(7, 8, bit(8))
    for (let i = 9; i < 15; i++) set(14 - i, 8, bit(i))
    for (let i = 0; i < 8; i++) set(size - 1 - i, 8, bit(i))
    for (let i = 8; i < 15; i++) set(8, size - 15 + i, bit(i))
    set(8, size - 8, true)
  }
  drawFormat(0) // reserves the format areas
  if (version >= 7) {
    const bits = versionBits(version)
    for (let i = 0; i < 18; i++) {
      const dark = ((bits >>> i) & 1) === 1
      const a = size - 11 + (i % 3)
      const b = Math.floor(i / 3)
      set(a, b, dark)
      set(b, a, dark)
    }
  }

  const data = codewords(bytes, version)
  let index = 0
  for (let right = size - 1; right >= 1; right -= 2) {
    if (right === 6) right = 5
    for (let vert = 0; vert < size; vert++) {
      for (let j = 0; j < 2; j++) {
        const x = right - j
        const upward = ((right + 1) & 2) === 0
        const y = upward ? size - 1 - vert : vert
        if (fixed[y][x]) continue
        if (index < data.length * 8) modules[y][x] = ((data[index >>> 3] >>> (7 - (index & 7))) & 1) === 1
        index++
      }
    }
  }

  const applyMask = (mask: number) => {
    for (let y = 0; y < size; y++) for (let x = 0; x < size; x++) if (!fixed[y][x] && MASKS[mask](x, y)) modules[y][x] = !modules[y][x]
  }
  let best = 0
  let bestScore = Infinity
  for (let mask = 0; mask < 8; mask++) {
    applyMask(mask)
    drawFormat(mask)
    const score = penalty(modules)
    if (score < bestScore) {
      best = mask
      bestScore = score
    }
    applyMask(mask) // undo (XOR)
  }
  applyMask(best)
  drawFormat(best)
  return modules
}

/** The standard mask penalty (runs, 2×2 blocks, finder-like patterns, dark balance). */
function penalty(modules: boolean[][]): number {
  const size = modules.length
  let score = 0
  const line = (get: (i: number) => boolean) => {
    let run = 1
    for (let i = 1; i <= size; i++) {
      if (i < size && get(i) === get(i - 1)) run++
      else {
        if (run >= 5) score += 3 + (run - 5)
        run = 1
      }
    }
    for (let i = 0; i + 7 <= size; i++) {
      const p = [0, 1, 2, 3, 4, 5, 6].map((k) => get(i + k))
      if (!(p[0] && !p[1] && p[2] && p[3] && p[4] && !p[5] && p[6])) continue
      const lightBefore = [1, 2, 3, 4].every((k) => i - k < 0 || !get(i - k))
      const lightAfter = [7, 8, 9, 10].every((k) => i + k >= size || !get(i + k))
      if (lightBefore || lightAfter) score += 40
    }
  }
  for (let y = 0; y < size; y++) line((x) => modules[y][x])
  for (let x = 0; x < size; x++) line((y) => modules[y][x])
  let dark = 0
  for (let y = 0; y < size; y++) {
    for (let x = 0; x < size; x++) {
      if (modules[y][x]) dark++
      if (x + 1 < size && y + 1 < size) {
        const c = modules[y][x]
        if (modules[y][x + 1] === c && modules[y + 1][x] === c && modules[y + 1][x + 1] === c) score += 3
      }
    }
  }
  score += Math.floor(Math.abs((dark * 100) / (size * size) - 50) / 5) * 10
  return score
}

/** An SVG (as markup) of the QR code for `text` with a 4-module quiet zone, or null when it does not fit. */
export function qrSvg(text: string, pixels = 180): string | null {
  const modules = encodeQr(text)
  if (!modules) return null
  const size = modules.length + 8
  let path = ''
  modules.forEach((row, y) => row.forEach((dark, x) => {
    if (dark) path += `M${x + 4} ${y + 4}h1v1h-1z`
  }))
  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${size} ${size}" width="${pixels}" height="${pixels}" shape-rendering="crispEdges" role="img" aria-label="QR code"><rect width="${size}" height="${size}" fill="#fff"/><path d="${path}" fill="#000"/></svg>`
}
