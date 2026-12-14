/**
 * A minimal Compound File Binary ([MS-CFB]) writer for encrypted Office packages
 * (src/io/encrypt.ts): version 3 (512-byte sectors), storages and streams, a FAT
 * with DIFAT sectors past the header's 109 entries (so packages of any size up
 * to the format's limits fit), and a mini stream for streams under 4,096 bytes.
 *
 * Layout written, in sector order:
 *
 *   header | FAT sectors | DIFAT sectors | directory | mini FAT | mini stream | large streams
 *
 * Every chain is contiguous. Sibling trees are balanced red-black trees sorted
 * the way [MS-CFB] 2.6.4 requires (shorter names first, then by upper-cased
 * UTF-16 code units). src/io/crypto.ts reads these files; src/scripts/vba/cfb.ts
 * is the VBA project's own small reader/writer and stays independent.
 */

const SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]
export const CFB = {
  SECTOR: 512,
  MINI_SECTOR: 64,
  MINI_CUTOFF: 4096,
  FREESECT: 0xffffffff,
  ENDOFCHAIN: 0xfffffffe,
  FATSECT: 0xfffffffd,
  DIFSECT: 0xfffffffc,
  NOSTREAM: 0xffffffff,
  /** FAT sector numbers held by the header itself. */
  HEADER_DIFAT: 109,
} as const

const ENTRIES_PER_SECTOR = CFB.SECTOR / 4

interface Node {
  name: string
  /** 1 storage, 2 stream, 5 root. */
  type: 1 | 2 | 5
  data: Uint8Array
  children: Node[]
  left: number
  right: number
  child: number
  /** 0 red, 1 black. */
  color: 0 | 1
  start: number
  size: number
}

/** [MS-CFB] 2.6.4 sibling order: shorter names first, then by upper-cased code units. */
export function compareCfbNames(a: string, b: string): number {
  if (a.length !== b.length) return a.length - b.length
  const ua = a.toUpperCase()
  const ub = b.toUpperCase()
  return ua < ub ? -1 : ua > ub ? 1 : 0
}

function node(name: string, type: Node['type'], data: Uint8Array = new Uint8Array()): Node {
  if (name.length > 31) throw new Error(`Compound file names are at most 31 characters: ${name}`)
  return { name, type, data, children: [], left: CFB.NOSTREAM, right: CFB.NOSTREAM, child: CFB.NOSTREAM, color: 1, start: CFB.ENDOFCHAIN, size: 0 }
}

/**
 * Writes a compound file. `streams` maps paths (`"EncryptionInfo"`,
 * `"\u0006DataSpaces/Version"`) to bytes, in any order; storages are created
 * from the paths. Throws for names longer than 31 characters or duplicate paths.
 */
export function writeCompoundFile(streams: ReadonlyArray<readonly [string, Uint8Array]>): Uint8Array {
  const root = node('Root Entry', 5)
  for (const [path, data] of streams) {
    const parts = path.split('/').filter(Boolean)
    if (!parts.length) throw new Error('A stream needs a name.')
    let parent = root
    parts.forEach((part, i) => {
      const last = i === parts.length - 1
      let found = parent.children.find((c) => c.name.toUpperCase() === part.toUpperCase())
      if (found && (last || found.type !== 1)) throw new Error(`Duplicate compound file entry: ${path}`)
      if (!found) {
        found = node(part, last ? 2 : 1, last ? data : undefined)
        parent.children.push(found)
      }
      parent = found
    })
  }

  // Directory order: the root first, then depth-first, siblings sorted.
  const nodes: Node[] = []
  const collect = (n: Node) => {
    nodes.push(n)
    n.children.sort((a, b) => compareCfbNames(a.name, b.name))
    n.children.forEach(collect)
  }
  collect(root)
  const indexOf = new Map(nodes.map((n, i) => [n, i]))
  // A balanced tree from the sorted siblings: every level black except an incomplete last
  // level, which is red, so every path has the same number of black nodes.
  const build = (sorted: Node[], lo: number, hi: number, depth: number, redDepth: number): number => {
    if (lo > hi) return CFB.NOSTREAM
    const mid = (lo + hi) >> 1
    const n = sorted[mid]
    n.left = build(sorted, lo, mid - 1, depth + 1, redDepth)
    n.right = build(sorted, mid + 1, hi, depth + 1, redDepth)
    n.color = depth === redDepth ? 0 : 1
    return indexOf.get(n)!
  }
  for (const n of nodes) {
    if (!n.children.length) continue
    const count = n.children.length
    const maxDepth = Math.floor(Math.log2(count))
    const full = count === 2 ** (maxDepth + 1) - 1
    n.child = build(n.children, 0, count - 1, 0, full ? -1 : maxDepth)
  }

  const sectorsFor = (size: number) => Math.ceil(size / CFB.SECTOR)
  const streamNodes = nodes.filter((n) => n.type === 2)
  const small = streamNodes.filter((n) => n.data.length < CFB.MINI_CUTOFF)
  const large = streamNodes.filter((n) => n.data.length >= CFB.MINI_CUTOFF)
  let miniSectors = 0
  for (const n of small) {
    n.size = n.data.length
    n.start = n.data.length ? miniSectors : CFB.ENDOFCHAIN
    miniSectors += Math.ceil(n.data.length / CFB.MINI_SECTOR)
  }
  for (const n of large) n.size = n.data.length
  const miniStreamSize = miniSectors * CFB.MINI_SECTOR
  const dirSectors = sectorsFor(nodes.length * 128)
  const miniFatSectors = sectorsFor(miniSectors * 4)
  const miniStreamSectors = sectorsFor(miniStreamSize)
  const largeSectors = large.reduce((n, s) => n + sectorsFor(s.data.length), 0)
  const contentSectors = dirSectors + miniFatSectors + miniStreamSectors + largeSectors

  // FAT and DIFAT sizes depend on each other: grow until the FAT covers every sector, its own included.
  let fatSectors = 1
  let difatSectors = 0
  for (;;) {
    difatSectors = fatSectors > CFB.HEADER_DIFAT ? Math.ceil((fatSectors - CFB.HEADER_DIFAT) / (ENTRIES_PER_SECTOR - 1)) : 0
    if (fatSectors * ENTRIES_PER_SECTOR >= contentSectors + fatSectors + difatSectors) break
    fatSectors++
  }
  const total = fatSectors + difatSectors + contentSectors
  if (total >= CFB.DIFSECT) throw new Error('The file is too large for a compound file.')

  const fat = new Uint32Array(fatSectors * ENTRIES_PER_SECTOR).fill(CFB.FREESECT)
  let next = 0
  const reserve = (count: number, mark: number) => {
    const first = next
    for (let i = 0; i < count; i++) fat[next++] = mark
    return first
  }
  const allocate = (count: number): number => {
    if (!count) return CFB.ENDOFCHAIN
    const first = next
    for (let i = 0; i < count; i++) fat[next + i] = i === count - 1 ? CFB.ENDOFCHAIN : next + i + 1
    next += count
    return first
  }
  const fatStart = reserve(fatSectors, CFB.FATSECT)
  const difatStart = difatSectors ? reserve(difatSectors, CFB.DIFSECT) : CFB.ENDOFCHAIN
  const dirStart = allocate(dirSectors)
  const miniFatStart = allocate(miniFatSectors)
  root.start = allocate(miniStreamSectors)
  root.size = miniStreamSize
  for (const n of large) n.start = allocate(sectorsFor(n.data.length))

  const out = new Uint8Array((total + 1) * CFB.SECTOR)
  const view = new DataView(out.buffer)
  const at = (sector: number) => (sector + 1) * CFB.SECTOR

  // Header ([MS-CFB] 2.2).
  out.set(SIGNATURE, 0)
  view.setUint16(0x18, 0x003e, true) // minor version
  view.setUint16(0x1a, 3, true) // major version 3: 512-byte sectors
  view.setUint16(0x1c, 0xfffe, true) // little-endian
  view.setUint16(0x1e, 9, true) // sector shift
  view.setUint16(0x20, 6, true) // mini sector shift
  view.setUint32(0x2c, fatSectors, true)
  view.setUint32(0x30, dirStart, true)
  view.setUint32(0x38, CFB.MINI_CUTOFF, true)
  view.setUint32(0x3c, miniFatSectors ? miniFatStart : CFB.ENDOFCHAIN, true)
  view.setUint32(0x40, miniFatSectors, true)
  view.setUint32(0x44, difatStart, true)
  view.setUint32(0x48, difatSectors, true)
  for (let i = 0; i < CFB.HEADER_DIFAT; i++) view.setUint32(0x4c + i * 4, i < fatSectors ? fatStart + i : CFB.FREESECT, true)

  // DIFAT sectors: 127 FAT sector numbers each, then the next DIFAT sector.
  for (let d = 0; d < difatSectors; d++) {
    const base = at(difatStart + d)
    for (let i = 0; i < ENTRIES_PER_SECTOR - 1; i++) {
      const fatIndex = CFB.HEADER_DIFAT + d * (ENTRIES_PER_SECTOR - 1) + i
      view.setUint32(base + i * 4, fatIndex < fatSectors ? fatStart + fatIndex : CFB.FREESECT, true)
    }
    view.setUint32(base + (ENTRIES_PER_SECTOR - 1) * 4, d === difatSectors - 1 ? CFB.ENDOFCHAIN : difatStart + d + 1, true)
  }

  // FAT.
  for (let i = 0; i < fat.length; i++) view.setUint32(at(fatStart) + i * 4, fat[i], true)

  // Directory ([MS-CFB] 2.6): 128 bytes per entry; unused entries have no siblings or child.
  nodes.forEach((n, i) => {
    const base = at(dirStart) + i * 128
    for (let c = 0; c < n.name.length; c++) view.setUint16(base + c * 2, n.name.charCodeAt(c), true)
    view.setUint16(base + 64, (n.name.length + 1) * 2, true)
    out[base + 66] = n.type
    out[base + 67] = n.color
    view.setUint32(base + 68, n.left, true)
    view.setUint32(base + 72, n.right, true)
    view.setUint32(base + 76, n.child, true)
    view.setUint32(base + 116, n.type === 1 ? 0 : n.start, true)
    view.setUint32(base + 120, n.type === 1 ? 0 : n.size, true)
  })
  for (let i = nodes.length; i < dirSectors * 4; i++) {
    const base = at(dirStart) + i * 128
    view.setUint32(base + 68, CFB.NOSTREAM, true)
    view.setUint32(base + 72, CFB.NOSTREAM, true)
    view.setUint32(base + 76, CFB.NOSTREAM, true)
  }

  // Mini FAT and mini stream.
  if (miniFatSectors) {
    const base = at(miniFatStart)
    for (let i = 0; i < miniFatSectors * ENTRIES_PER_SECTOR; i++) view.setUint32(base + i * 4, CFB.FREESECT, true)
    for (const n of small) {
      const count = Math.ceil(n.data.length / CFB.MINI_SECTOR)
      for (let i = 0; i < count; i++) view.setUint32(base + (n.start + i) * 4, i === count - 1 ? CFB.ENDOFCHAIN : n.start + i + 1, true)
    }
    const miniBase = at(root.start)
    for (const n of small) if (n.data.length) out.set(n.data, miniBase + n.start * CFB.MINI_SECTOR)
  }
  for (const n of large) out.set(n.data, at(n.start))
  return out
}
