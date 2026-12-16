/**
 * A small Compound File Binary ([MS-CFB]) reader and writer, enough for
 * vbaProject.bin: storages and streams, FAT/DIFAT/mini FAT, version 3
 * (512-byte sectors) and version 4 (4096-byte sectors) on read, version 3
 * on write.
 *
 * Pure code (no DOM), used on the UI thread, in tests and by the Excel check
 * script. src/io/crypto.ts reads encrypted packages separately; this module
 * is independent so the VBA code is self-contained.
 */

const SIGNATURE = [0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]
const FREESECT = 0xffffffff
const ENDOFCHAIN = 0xfffffffe
const FATSECT = 0xfffffffd
const NOSTREAM = 0xffffffff
const MINI_CUTOFF = 4096

export interface CfbEntry {
  /** Full path with '/' separators, e.g. "VBA/dir". The root is "". */
  path: string
  name: string
  type: 'storage' | 'stream' | 'root'
  /** Stream bytes (empty for storages). */
  data: Uint8Array
}

export function isCompoundFile(bytes: Uint8Array): boolean {
  return bytes.length >= 512 && SIGNATURE.every((b, i) => bytes[i] === b)
}

/** Reads every storage and stream of a compound file. */
export function readCfb(bytes: Uint8Array): CfbEntry[] {
  if (!isCompoundFile(bytes)) throw new Error('Not a compound file.')
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const u32 = (at: number) => view.getUint32(at, true)
  const u16 = (at: number) => view.getUint16(at, true)
  const sectorSize = 1 << u16(30)
  const miniSectorSize = 1 << u16(32)
  const numFatSectors = u32(44)
  const firstDirSector = u32(48)
  const miniCutoff = u32(56)
  const firstMiniFat = u32(60)
  const numMiniFat = u32(64)
  let difatSector = u32(68)
  const numDifat = u32(72)
  const sectorOffset = (sector: number) => (sector + 1) * sectorSize
  // Untrusted bytes: only the sizes the format allows, and no chain longer than the file.
  if ((sectorSize !== 512 && sectorSize !== 4096) || miniSectorSize !== 64) throw new Error('Damaged compound file (bad sector size).')
  const maxSectors = Math.ceil(bytes.length / sectorSize)

  // DIFAT: 109 entries in the header, then chained DIFAT sectors.
  const fatSectors: number[] = []
  for (let i = 0; i < 109 && fatSectors.length < numFatSectors; i++) {
    const s = u32(76 + i * 4)
    if (s !== FREESECT) fatSectors.push(s)
  }
  for (let n = 0; n < numDifat && n <= maxSectors && fatSectors.length < numFatSectors && difatSector !== ENDOFCHAIN && difatSector !== FREESECT; n++) {
    const base = sectorOffset(difatSector)
    const per = sectorSize / 4 - 1
    for (let i = 0; i < per && fatSectors.length < numFatSectors; i++) {
      const s = u32(base + i * 4)
      if (s !== FREESECT) fatSectors.push(s)
    }
    difatSector = u32(base + per * 4)
  }
  const fat: number[] = []
  for (const s of fatSectors) {
    const base = sectorOffset(s)
    for (let i = 0; i < sectorSize / 4; i++) fat.push(base + i * 4 + 4 <= bytes.length ? u32(base + i * 4) : FREESECT)
  }
  const chain = (start: number): number[] => {
    const out: number[] = []
    const seen = new Set<number>()
    for (let s = start; s !== ENDOFCHAIN && s !== FREESECT && s < fat.length; s = fat[s]) {
      if (seen.has(s)) throw new Error('Damaged compound file (FAT loop).')
      seen.add(s)
      out.push(s)
    }
    return out
  }
  const readChain = (start: number, size?: number): Uint8Array => {
    const sectors = chain(start)
    const out = new Uint8Array(sectors.length * sectorSize)
    sectors.forEach((s, i) => out.set(bytes.subarray(sectorOffset(s), sectorOffset(s) + sectorSize), i * sectorSize))
    return size === undefined ? out : out.subarray(0, size)
  }

  const dir = readChain(firstDirSector)
  const dirView = new DataView(dir.buffer, dir.byteOffset, dir.byteLength)
  interface Raw { name: string; type: number; left: number; right: number; child: number; start: number; size: number }
  const raw: Raw[] = []
  for (let at = 0; at + 128 <= dir.length; at += 128) {
    const nameLength = dirView.getUint16(at + 64, true)
    let name = ''
    for (let i = 0; i + 2 < nameLength && i < 64; i += 2) name += String.fromCharCode(dirView.getUint16(at + i, true))
    raw.push({
      name,
      type: dir[at + 66],
      left: dirView.getUint32(at + 68, true),
      right: dirView.getUint32(at + 72, true),
      child: dirView.getUint32(at + 76, true),
      start: dirView.getUint32(at + 116, true),
      size: sectorSize === 512 ? dirView.getUint32(at + 120, true) : dirView.getUint32(at + 120, true) + dirView.getUint32(at + 124, true) * 2 ** 32,
    })
  }
  const root = raw[0]
  if (!root || root.type !== 5) throw new Error('Damaged compound file (no root entry).')
  const miniStream = readChain(root.start, root.size)
  const miniFat: number[] = []
  if (numMiniFat) {
    const mf = readChain(firstMiniFat)
    const mv = new DataView(mf.buffer, mf.byteOffset, mf.byteLength)
    for (let i = 0; i + 4 <= mf.length; i += 4) miniFat.push(mv.getUint32(i, true))
  }
  const readMini = (start: number, size: number): Uint8Array => {
    const out = new Uint8Array(size)
    let s = start
    let written = 0
    const seen = new Set<number>()
    while (written < size && s !== ENDOFCHAIN && s < miniFat.length) {
      if (seen.has(s)) throw new Error('Damaged compound file (mini FAT loop).')
      seen.add(s)
      const take = Math.min(miniSectorSize, size - written)
      out.set(miniStream.subarray(s * miniSectorSize, s * miniSectorSize + take), written)
      written += take
      s = miniFat[s]
    }
    return out
  }

  const entries: CfbEntry[] = [{ path: '', name: root.name, type: 'root', data: new Uint8Array() }]
  const visit = (index: number, parent: string, depth: number) => {
    if (index === NOSTREAM || index >= raw.length || depth > 64) return
    const e = raw[index]
    visit(e.left, parent, depth + 1)
    const path = parent ? `${parent}/${e.name}` : e.name
    if (e.type === 1) {
      entries.push({ path, name: e.name, type: 'storage', data: new Uint8Array() })
      visit(e.child, path, depth + 1)
    } else if (e.type === 2) {
      const data = e.size < miniCutoff ? readMini(e.start, e.size) : readChain(e.start, e.size)
      entries.push({ path, name: e.name, type: 'stream', data: data.slice() })
    }
    visit(e.right, parent, depth + 1)
  }
  visit(root.child, '', 0)
  return entries
}

/** A stream of a compound file by path, compared case-insensitively as CFB names are. */
export function cfbStream(entries: CfbEntry[], path: string): Uint8Array | null {
  const wanted = path.toUpperCase()
  return entries.find((e) => e.type === 'stream' && e.path.toUpperCase() === wanted)?.data ?? null
}

// ------------------------------------------------------------------ writer

/** CFB sibling order: shorter names first, then by upper-case UTF-16 code units. */
function compareNames(a: string, b: string): number {
  if (a.length !== b.length) return a.length - b.length
  const ua = a.toUpperCase()
  const ub = b.toUpperCase()
  return ua < ub ? -1 : ua > ub ? 1 : 0
}

interface Node {
  name: string
  type: 1 | 2 | 5
  data: Uint8Array
  children: Node[]
  left: number
  right: number
  child: number
  color: 0 | 1
  start: number
}

/**
 * Writes a version 3 compound file. `streams` maps paths ("VBA/dir", "PROJECT")
 * to bytes; storages are created from the paths. Sibling trees are balanced
 * red-black trees, as the format requires.
 */
export function writeCfb(streams: Record<string, Uint8Array>): Uint8Array {
  const root: Node = { name: 'Root Entry', type: 5, data: new Uint8Array(), children: [], left: NOSTREAM, right: NOSTREAM, child: NOSTREAM, color: 1, start: ENDOFCHAIN }
  for (const [path, data] of Object.entries(streams)) {
    const parts = path.split('/').filter(Boolean)
    let parent = root
    parts.forEach((part, i) => {
      const last = i === parts.length - 1
      let node = parent.children.find((c) => c.name.toUpperCase() === part.toUpperCase())
      if (!node) {
        node = { name: part, type: last ? 2 : 1, data: last ? data : new Uint8Array(), children: [], left: NOSTREAM, right: NOSTREAM, child: NOSTREAM, color: 1, start: ENDOFCHAIN }
        parent.children.push(node)
      }
      parent = node
    })
  }
  // Directory order: root first, then depth-first.
  const nodes: Node[] = []
  const collect = (node: Node) => {
    nodes.push(node)
    node.children.sort((a, b) => compareNames(a.name, b.name))
    node.children.forEach(collect)
  }
  collect(root)
  const indexOf = new Map(nodes.map((n, i) => [n, i]))
  const build = (sorted: Node[], lo: number, hi: number, depth: number, redDepth: number): number => {
    if (lo > hi) return NOSTREAM
    const mid = (lo + hi) >> 1
    const node = sorted[mid]
    node.left = build(sorted, lo, mid - 1, depth + 1, redDepth)
    node.right = build(sorted, mid + 1, hi, depth + 1, redDepth)
    node.color = depth === redDepth ? 0 : 1
    return indexOf.get(node)!
  }
  for (const node of nodes) {
    if (!node.children.length) continue
    const n = node.children.length
    // Depth of the deepest level, and whether it is full; an incomplete last level is red.
    const maxDepth = Math.floor(Math.log2(n))
    const full = n === 2 ** (maxDepth + 1) - 1
    node.child = build(node.children, 0, n - 1, 0, full ? -1 : maxDepth)
  }

  const SECTOR = 512
  const MINI = 64
  const streamsOnly = nodes.filter((n) => n.type === 2)
  const small = streamsOnly.filter((n) => n.data.length < MINI_CUTOFF)
  const large = streamsOnly.filter((n) => n.data.length >= MINI_CUTOFF)
  // Mini stream layout.
  let miniSectors = 0
  for (const n of small) {
    n.start = n.data.length ? miniSectors : ENDOFCHAIN
    miniSectors += Math.ceil(n.data.length / MINI)
  }
  const miniStreamSize = miniSectors * MINI
  const sectorsFor = (size: number) => Math.ceil(size / SECTOR)
  const dirSectors = sectorsFor(nodes.length * 128)
  const miniFatSectors = sectorsFor(miniSectors * 4)
  const miniStreamSectors = sectorsFor(miniStreamSize)
  const largeSectors = large.reduce((n, s) => n + sectorsFor(s.data.length), 0)
  const contentSectors = dirSectors + miniFatSectors + miniStreamSectors + largeSectors
  let fatSectors = 1
  while (fatSectors * (SECTOR / 4) < contentSectors + fatSectors) fatSectors++
  if (fatSectors > 109) throw new Error('Compound file too large for this writer.')

  const total = fatSectors + contentSectors
  const fat = new Array<number>(fatSectors * (SECTOR / 4)).fill(FREESECT)
  let next = 0
  const allocate = (count: number): number => {
    if (!count) return ENDOFCHAIN
    const first = next
    for (let i = 0; i < count; i++) fat[next + i] = i === count - 1 ? ENDOFCHAIN : next + i + 1
    next += count
    return first
  }
  for (let i = 0; i < fatSectors; i++) fat[next++] = FATSECT
  const dirStart = allocate(dirSectors)
  const miniFatStart = allocate(miniFatSectors)
  root.start = allocate(miniStreamSectors)
  for (const n of large) n.start = allocate(sectorsFor(n.data.length))

  const out = new Uint8Array((total + 1) * SECTOR)
  const view = new DataView(out.buffer)
  // Header.
  out.set(SIGNATURE, 0)
  view.setUint16(24, 0x003e, true)
  view.setUint16(26, 3, true)
  view.setUint16(28, 0xfffe, true)
  view.setUint16(30, 9, true)
  view.setUint16(32, 6, true)
  view.setUint32(44, fatSectors, true)
  view.setUint32(48, dirStart, true)
  view.setUint32(56, MINI_CUTOFF, true)
  view.setUint32(60, miniFatSectors ? miniFatStart : ENDOFCHAIN, true)
  view.setUint32(64, miniFatSectors, true)
  view.setUint32(68, ENDOFCHAIN, true)
  view.setUint32(72, 0, true)
  for (let i = 0; i < 109; i++) view.setUint32(76 + i * 4, i < fatSectors ? i : FREESECT, true)
  const at = (sector: number) => (sector + 1) * SECTOR
  // FAT.
  fat.forEach((value, i) => view.setUint32(at(0) + i * 4, value, true))
  // Directory.
  nodes.forEach((node, i) => {
    const base = at(dirStart) + i * 128
    const name = node.name.slice(0, 31)
    for (let c = 0; c < name.length; c++) view.setUint16(base + c * 2, name.charCodeAt(c), true)
    view.setUint16(base + 64, (name.length + 1) * 2, true)
    out[base + 66] = node.type
    out[base + 67] = node.color
    view.setUint32(base + 68, node.left, true)
    view.setUint32(base + 72, node.right, true)
    view.setUint32(base + 76, node.child, true)
    view.setUint32(base + 116, node.type === 1 ? 0 : node.start, true)
    view.setUint32(base + 120, node.type === 5 ? miniStreamSize : node.type === 2 ? node.data.length : 0, true)
  })
  for (let i = nodes.length; i < dirSectors * 4; i++) {
    const base = at(dirStart) + i * 128
    view.setUint32(base + 68, NOSTREAM, true)
    view.setUint32(base + 72, NOSTREAM, true)
    view.setUint32(base + 76, NOSTREAM, true)
  }
  // Mini FAT and mini stream.
  if (miniFatSectors) {
    const base = at(miniFatStart)
    for (let i = 0; i < miniFatSectors * (SECTOR / 4); i++) view.setUint32(base + i * 4, FREESECT, true)
    for (const n of small) {
      const count = Math.ceil(n.data.length / MINI)
      for (let i = 0; i < count; i++) view.setUint32(base + (n.start + i) * 4, i === count - 1 ? ENDOFCHAIN : n.start + i + 1, true)
    }
  }
  const miniBase = at(root.start === ENDOFCHAIN ? 0 : root.start)
  for (const n of small) if (n.data.length) out.set(n.data, miniBase + n.start * MINI)
  for (const n of large) out.set(n.data, at(n.start))
  return out
}
