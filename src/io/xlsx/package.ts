import type JSZipType from 'jszip'
import { attr, children, NS, parseXml, serializeXml, xml } from './xml'

/**
 * The OPC package (the zip) behind an .xlsx: parts, relationships, content types.
 *
 * Import reads parts through it; export loads what ExcelJS wrote, lets each part
 * module add or patch parts, then writes the zip again. Parsed XML documents are
 * cached and written back on `generate()`, so several modules can patch the same
 * part (the worksheet, mostly) without re-parsing.
 */

export const REL = {
  officeDocument: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument',
  worksheet: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet',
  sharedStrings: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings',
  styles: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles',
  theme: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme',
  drawing: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing',
  image: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
  chart: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart',
  chartEx: 'http://schemas.microsoft.com/office/2014/relationships/chartEx',
  chartStyle: 'http://schemas.microsoft.com/office/2011/relationships/chartStyle',
  chartColors: 'http://schemas.microsoft.com/office/2011/relationships/chartColorStyle',
  comments: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments',
  vmlDrawing: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing',
  threadedComment: 'http://schemas.microsoft.com/office/2017/10/relationships/threadedComment',
  person: 'http://schemas.microsoft.com/office/2017/10/relationships/person',
  hyperlink: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
  table: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table',
  pivotTable: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable',
  sheetMetadata: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata',
  vbaProject: 'http://schemas.microsoft.com/office/2006/relationships/vbaProject',
  externalLink: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink',
  customXml: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml',
  slicer: 'http://schemas.microsoft.com/office/2007/relationships/slicer',
  printerSettings: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings',
  ctrlProp: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/ctrlProp',
  oleObject: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject',
  richValue: 'http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue',
} as const

export const CONTENT_TYPE = {
  drawing: 'application/vnd.openxmlformats-officedocument.drawing+xml',
  chart: 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
  chartEx: 'application/vnd.ms-office.chartex+xml',
  chartStyle: 'application/vnd.ms-office.chartstyle+xml',
  chartColors: 'application/vnd.ms-office.chartcolorstyle+xml',
  comments: 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml',
  vml: 'application/vnd.openxmlformats-officedocument.vmlDrawing',
  threadedComment: 'application/vnd.ms-excel.threadedcomments+xml',
  person: 'application/vnd.ms-excel.person+xml',
  table: 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml',
  metadata: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml',
  theme: 'application/vnd.openxmlformats-officedocument.theme+xml',
  customXml: 'application/xml',
  vbaProject: 'application/vnd.ms-office.vbaProject',
  macroWorkbook: 'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
} as const

export interface Relationship {
  id: string
  type: string
  /** Absolute part path inside the zip (no leading slash), or the URL for external targets. */
  target: string
  external: boolean
}

/** Folder of a part path, with a trailing slash ('' for the root). */
function folderOf(partPath: string): string {
  const i = partPath.lastIndexOf('/')
  return i < 0 ? '' : partPath.slice(0, i + 1)
}

/** Resolves a relationship target against the part that owns the relationship. */
export function resolveTarget(partPath: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1)
  const parts = (folderOf(partPath) + target).split('/')
  const out: string[] = []
  for (const part of parts) {
    if (part === '..') out.pop()
    else if (part !== '.' && part !== '') out.push(part)
  }
  return out.join('/')
}

/** A target path relative to the owning part, as Excel writes them. */
export function relativeTarget(fromPart: string, toPart: string): string {
  const from = folderOf(fromPart).split('/').filter(Boolean)
  const to = toPart.split('/')
  let common = 0
  while (common < from.length && common < to.length - 1 && from[common] === to[common]) common++
  return [...Array(from.length - common).fill('..'), ...to.slice(common)].join('/')
}

export function relsPathOf(partPath: string): string {
  const folder = folderOf(partPath)
  return `${folder}_rels/${partPath.slice(folder.length)}.rels`
}

/** Limits on what a zip package (.xlsx, .xlsm, .ods, backup .zip) may unpack to: a small file must not become gigabytes. */
export interface ZipLimits {
  /** All entries together, uncompressed. */
  totalBytes: number
  /** One entry, uncompressed. */
  entryBytes: number
  entries: number
}

export const ZIP_LIMITS: ZipLimits = { totalBytes: 1024 * 1024 * 1024, entryBytes: 512 * 1024 * 1024, entries: 100_000 }

export class ZipTooLargeError extends Error {
  constructor(what: string) {
    super(`This file was not opened: ${what}. It may be damaged, or built to exhaust memory.`)
    this.name = 'ZipTooLargeError'
  }
}

const mb = (bytes: number) => `${Math.round(bytes / (1024 * 1024)).toLocaleString('en-US')} MB`

/**
 * Checks a loaded zip's directory against the limits before anything is unpacked: the
 * sizes each entry declares. (An entry that lies about its size is caught when it is read,
 * see `checkEntrySize`.)
 */
export function checkZipSizes(zip: JSZipType, limits: ZipLimits = ZIP_LIMITS): void {
  const files = Object.values(zip.files).filter((file) => !file.dir)
  if (files.length > limits.entries) throw new ZipTooLargeError(`it holds ${files.length.toLocaleString('en-US')} parts (the limit is ${limits.entries.toLocaleString('en-US')})`)
  let total = 0
  for (const file of files) {
    // JSZip keeps each entry's declared size on its (internal) compressed data object.
    const declared = Number((file as unknown as { _data?: { uncompressedSize?: unknown } })._data?.uncompressedSize ?? 0)
    const size = Number.isFinite(declared) && declared > 0 ? declared : 0
    if (size > limits.entryBytes) throw new ZipTooLargeError(`the part "${file.name}" unpacks to ${mb(size)} (the limit is ${mb(limits.entryBytes)})`)
    total += size
    if (total > limits.totalBytes) throw new ZipTooLargeError(`it unpacks to more than ${mb(limits.totalBytes)}`)
  }
}

/** An entry as read must not exceed the per-entry limit, whatever its header said. */
export function checkEntrySize(name: string, length: number, limits: ZipLimits = ZIP_LIMITS): void {
  if (length > limits.entryBytes) throw new ZipTooLargeError(`the part "${name}" unpacks to more than ${mb(limits.entryBytes)}`)
}

export class XlsxPackage {
  private readonly docs = new Map<string, Document>()
  private readonly relsCache = new Map<string, Relationship[]>()
  private readonly dirtyRels = new Set<string>()

  private constructor(readonly zip: JSZipType) {}

  static async load(bytes: Uint8Array | ArrayBuffer, limits: ZipLimits = ZIP_LIMITS): Promise<XlsxPackage> {
    const { default: JSZip } = await import('jszip')
    const zip = await JSZip.loadAsync(bytes)
    checkZipSizes(zip, limits)
    return new XlsxPackage(zip)
  }

  has(path: string): boolean {
    return this.zip.file(path) !== null
  }

  /** Every part path, in zip order. */
  paths(): string[] {
    return Object.keys(this.zip.files).filter((path) => !this.zip.files[path].dir)
  }

  async text(path: string): Promise<string | null> {
    const file = this.zip.file(path)
    if (!file) return null
    const text = await file.async('string')
    checkEntrySize(path, text.length)
    return text
  }

  async bytes(path: string): Promise<Uint8Array | null> {
    const file = this.zip.file(path)
    if (!file) return null
    const data = await file.async('uint8array')
    checkEntrySize(path, data.length)
    return data
  }

  /** Parsed part, cached; later edits to it are written back by generate(). */
  async xml(path: string): Promise<Document | null> {
    const cached = this.docs.get(path)
    if (cached) return cached
    const source = await this.text(path)
    if (source === null) return null
    const doc = parseXml(source)
    if (doc) this.docs.set(path, doc)
    return doc
  }

  setXml(path: string, doc: Document): void {
    this.docs.set(path, doc)
  }

  setText(path: string, value: string): void {
    this.docs.delete(path)
    this.zip.file(path, value)
  }

  setBytes(path: string, value: Uint8Array): void {
    this.docs.delete(path)
    this.zip.file(path, value)
  }

  remove(path: string): void {
    this.docs.delete(path)
    this.zip.remove(path)
  }

  async rels(partPath: string): Promise<Relationship[]> {
    const cached = this.relsCache.get(partPath)
    if (cached) return cached
    const doc = await this.xml(relsPathOf(partPath))
    const list: Relationship[] = children(doc?.documentElement, 'Relationship').map((el) => {
      const external = attr(el, 'TargetMode') === 'External'
      const target = attr(el, 'Target') ?? ''
      return { id: attr(el, 'Id') ?? '', type: attr(el, 'Type') ?? '', target: external ? target : resolveTarget(partPath, target), external }
    })
    this.relsCache.set(partPath, list)
    return list
  }

  async rel(partPath: string, id: string | null): Promise<Relationship | null> {
    if (!id) return null
    return (await this.rels(partPath)).find((rel) => rel.id === id) ?? null
  }

  async relsOfType(partPath: string, type: string): Promise<Relationship[]> {
    return (await this.rels(partPath)).filter((rel) => rel.type === type)
  }

  /** Adds a relationship and returns its id. Targets are part paths (or URLs when external). */
  async addRel(partPath: string, type: string, target: string, external = false): Promise<string> {
    const list = await this.rels(partPath)
    const used = new Set(list.map((rel) => rel.id))
    let n = list.length + 1
    while (used.has(`rId${n}`)) n++
    const id = `rId${n}`
    list.push({ id, type, target, external })
    this.dirtyRels.add(partPath)
    return id
  }

  /** A part path that does not exist yet: `xl/charts/chart{n}.xml`. */
  freePath(pattern: (n: number) => string): string {
    for (let n = 1; ; n++) {
      const candidate = pattern(n)
      if (!this.has(candidate) && !this.docs.has(candidate)) return candidate
    }
  }

  async addOverride(partPath: string, contentType: string): Promise<void> {
    const doc = await this.xml('[Content_Types].xml')
    if (!doc) throw new Error('The workbook has no [Content_Types].xml.')
    const root = doc.documentElement
    const name = `/${partPath}`
    if (children(root, 'Override').some((el) => attr(el, 'PartName') === name)) return
    const el = doc.createElementNS(NS.contentTypes, 'Override')
    el.setAttribute('PartName', name)
    el.setAttribute('ContentType', contentType)
    root.appendChild(el)
  }

  async setOverride(partPath: string, contentType: string): Promise<void> {
    const doc = await this.xml('[Content_Types].xml')
    const existing = children(doc?.documentElement, 'Override').find((el) => attr(el, 'PartName') === `/${partPath}`)
    if (existing) existing.setAttribute('ContentType', contentType)
    else await this.addOverride(partPath, contentType)
  }

  async addDefault(extension: string, contentType: string): Promise<void> {
    const doc = await this.xml('[Content_Types].xml')
    if (!doc) throw new Error('The workbook has no [Content_Types].xml.')
    const root = doc.documentElement
    if (children(root, 'Default').some((el) => attr(el, 'Extension')?.toLowerCase() === extension.toLowerCase())) return
    const el = doc.createElementNS(NS.contentTypes, 'Default')
    el.setAttribute('Extension', extension)
    el.setAttribute('ContentType', contentType)
    // Defaults must come before Overrides.
    const firstOverride = children(root, 'Override')[0]
    if (firstOverride) root.insertBefore(el, firstOverride)
    else root.appendChild(el)
  }

  async contentTypeOf(partPath: string): Promise<string | null> {
    const doc = await this.xml('[Content_Types].xml')
    const root = doc?.documentElement
    const override = children(root, 'Override').find((el) => attr(el, 'PartName') === `/${partPath}`)
    if (override) return attr(override, 'ContentType')
    const ext = partPath.split('.').pop()?.toLowerCase()
    const def = children(root, 'Default').find((el) => attr(el, 'Extension')?.toLowerCase() === ext)
    return def ? attr(def, 'ContentType') : null
  }

  async generate(): Promise<Uint8Array> {
    for (const partPath of this.dirtyRels) {
      const list = this.relsCache.get(partPath) ?? []
      const body = list.map((rel) => xml('Relationship', {
        Id: rel.id,
        Type: rel.type,
        Target: rel.external ? rel.target : relativeTarget(partPath, rel.target),
        TargetMode: rel.external ? 'External' : undefined,
      })).join('')
      this.docs.delete(relsPathOf(partPath))
      this.zip.file(relsPathOf(partPath), `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS.pkgRel}">${body}</Relationships>`)
    }
    for (const [path, doc] of this.docs) {
      if (path.endsWith('.rels') && [...this.dirtyRels].some((part) => relsPathOf(part) === path)) continue
      this.zip.file(path, serializeXml(doc))
    }
    return this.zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' })
  }
}

/** The workbook part (normally xl/workbook.xml), found through the package relationships. */
export async function workbookPartOf(pkg: XlsxPackage): Promise<string> {
  const root = await pkg.relsOfType('', REL.officeDocument)
  return root[0]?.target ?? 'xl/workbook.xml'
}
