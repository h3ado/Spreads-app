/**
 * Reading the VBA module source out of an Excel vbaProject.bin ([MS-OVBA]),
 * and building a minimal vbaProject.bin from module sources (for tests and
 * the Excel check file).
 *
 * The app never runs VBA. Imported projects are kept byte for byte in the
 * workbook (extras `vbaProject`) and written back into .xlsm exports; the
 * source shown read-only in the script editor comes from here.
 */
import { cfbStream, readCfb, writeCfb } from './cfb'
import { compress, decompress, encryptData } from './ovba'

export type VbaModuleKind = 'standard' | 'document' | 'class'

/** Largest vbaProject.bin read (bytes); larger projects are refused, not parsed. */
export const MAX_PROJECT_BYTES = 16 * 1024 * 1024
/** Largest decompressed module source (bytes). */
export const MAX_MODULE_BYTES = 2 * 1024 * 1024
/** Most modules read from one project. */
export const MAX_MODULES = 500

export interface VbaModule {
  name: string
  /** Stream name inside the VBA storage (usually the module name). */
  streamName: string
  kind: VbaModuleKind
  /** Source text, Attribute lines included, with \n line ends. */
  source: string
}

export interface VbaProject {
  name: string
  codePage: number
  modules: VbaModule[]
}

function decoderFor(codePage: number): TextDecoder {
  const labels: Record<number, string> = { 1252: 'windows-1252', 1250: 'windows-1250', 1251: 'windows-1251', 932: 'shift_jis', 936: 'gbk', 949: 'euc-kr', 950: 'big5', 65001: 'utf-8' }
  try {
    return new TextDecoder(labels[codePage] ?? `windows-${codePage}`)
  } catch {
    return new TextDecoder('windows-1252')
  }
}

const utf16 = (bytes: Uint8Array) => {
  let s = ''
  for (let i = 0; i + 1 < bytes.length; i += 2) s += String.fromCharCode(bytes[i] | (bytes[i + 1] << 8))
  return s
}

/** Parses the decompressed `dir` stream into the project name, code page and module records. */
export function parseDir(dir: Uint8Array): { name: string; codePage: number; modules: Array<{ name: string; streamName: string; offset: number; kind: VbaModuleKind }> } {
  const view = new DataView(dir.buffer, dir.byteOffset, dir.byteLength)
  let pos = 0
  let codePage = 1252
  let projectName = ''
  const modules: Array<{ name: string; streamName: string; offset: number; kind: VbaModuleKind }> = []
  let current: { name: string; streamName: string; offset: number; kind: VbaModuleKind; unicodeName?: string; unicodeStream?: string } | null = null
  const decode = (bytes: Uint8Array) => decoderFor(codePage).decode(bytes)
  while (pos + 6 <= dir.length) {
    const id = view.getUint16(pos, true)
    const size = view.getUint32(pos + 2, true)
    pos += 6
    if (pos + size > dir.length) break
    const data = dir.subarray(pos, pos + size)
    pos += size
    switch (id) {
      case 0x0003: if (size >= 2) codePage = view.getUint16(pos - size, true); break
      case 0x0004: projectName = decode(data); break
      // PROJECTVERSION: Size is 4 (the Reserved field) but Major (4 bytes) and Minor (2 bytes) follow it.
      case 0x0009: pos = Math.min(dir.length, pos + 2); break
      case 0x0019:
        if (modules.length >= MAX_MODULES) {
          pos = dir.length
          current = null
          break
        }
        if (current) modules.push(finish(current))
        current = { name: decode(data), streamName: decode(data), offset: 0, kind: 'standard' }
        break
      case 0x0047: if (current) current.unicodeName = utf16(data); break
      case 0x001a: if (current) current.streamName = decode(data); break
      case 0x0032: if (current) current.unicodeStream = utf16(data); break
      case 0x0031: if (current && size >= 4) current.offset = view.getUint32(pos - size, true); break
      case 0x0021: if (current) current.kind = 'standard'; break
      case 0x0022: if (current) current.kind = 'class'; break
      case 0x002b:
        if (current) modules.push(finish(current))
        current = null
        break
      case 0x0010: pos = dir.length; break
      default: break
    }
  }
  if (current) modules.push(finish(current))
  return { name: projectName, codePage, modules }

  function finish(m: { name: string; streamName: string; offset: number; kind: VbaModuleKind; unicodeName?: string; unicodeStream?: string }) {
    return { name: m.unicodeName || m.name, streamName: m.unicodeStream || m.streamName, offset: m.offset, kind: m.kind }
  }
}

/**
 * Reads the project name and every module's source from vbaProject.bin bytes. The bytes are
 * untrusted: the project is refused over MAX_PROJECT_BYTES, a module over MAX_MODULE_BYTES is
 * left unread (with a note in its place), at most MAX_MODULES are read, and nothing is run.
 */
export function readVbaProject(bin: Uint8Array): VbaProject {
  if (bin.length > MAX_PROJECT_BYTES) throw new Error(`The VBA project is larger than ${MAX_PROJECT_BYTES / 1024 / 1024} MB; it is not read.`)
  const entries = readCfb(bin)
  const dirStream = cfbStream(entries, 'VBA/dir')
  if (!dirStream) throw new Error('The VBA project has no dir stream.')
  const dir = parseDir(decompress(dirStream, 0, MAX_MODULE_BYTES))
  // Document modules are listed as Document= lines in the PROJECT stream; the dir stream marks them only as "class".
  const projectText = new TextDecoder('windows-1252').decode(cfbStream(entries, 'PROJECT') ?? new Uint8Array())
  const documents = new Set([...projectText.matchAll(/^Document=([^/\r\n]+)\//gm)].map((m) => m[1].toLowerCase()))
  const decoder = decoderFor(dir.codePage)
  const modules: VbaModule[] = dir.modules.map((m) => {
    const stream = cfbStream(entries, `VBA/${m.streamName}`)
    let source = ''
    if (stream && m.offset < stream.length) {
      try {
        source = decoder.decode(decompress(stream, m.offset, MAX_MODULE_BYTES))
      } catch (error) {
        source = `' Could not read this module: ${error instanceof Error ? error.message : String(error)}`
      }
    }
    return { name: m.name, streamName: m.streamName, kind: documents.has(m.name.toLowerCase()) ? 'document' : m.kind, source: source.replace(/\r\n?/g, '\n').replace(/\0+$/, '') }
  })
  return { name: dir.name, codePage: dir.codePage, modules }
}

/** Source as the VB editor shows it: without the hidden `Attribute VB_…` header lines. */
export function visibleSource(source: string): string {
  return source.split('\n').filter((line) => !/^Attribute VB_/i.test(line)).join('\n').replace(/^\n+/, '')
}

// ------------------------------------------------------------------ building a project

const DOCUMENT_BASES: Record<string, string> = {
  workbook: '0{00020819-0000-0000-C000-000000000046}',
  sheet: '0{00020820-0000-0000-C000-000000000046}',
}

export interface BuildModule {
  name: string
  kind: 'standard' | 'workbook' | 'sheet'
  /** VBA code without the Attribute header (it is added). */
  code: string
}

function cp1252(text: string): Uint8Array {
  const out = new Uint8Array(text.length)
  for (let i = 0; i < text.length; i++) out[i] = text.charCodeAt(i) < 256 ? text.charCodeAt(i) : 0x3f
  return out
}
function utf16le(text: string): Uint8Array {
  const out = new Uint8Array(text.length * 2)
  for (let i = 0; i < text.length; i++) {
    out[i * 2] = text.charCodeAt(i) & 0xff
    out[i * 2 + 1] = text.charCodeAt(i) >> 8
  }
  return out
}

class Writer {
  private bytes: number[] = []
  u16(v: number) { this.bytes.push(v & 0xff, (v >> 8) & 0xff); return this }
  u32(v: number) { for (let i = 0; i < 4; i++) this.bytes.push((v >>> (8 * i)) & 0xff); return this }
  raw(data: Uint8Array) { for (const b of data) this.bytes.push(b); return this }
  record(id: number, data: Uint8Array) { return this.u16(id).u32(data.length).raw(data) }
  done() { return Uint8Array.from(this.bytes) }
}

function moduleSource(module: BuildModule): string {
  const lines = [`Attribute VB_Name = "${module.name}"`]
  if (module.kind !== 'standard') {
    lines.push(
      `Attribute VB_Base = "${DOCUMENT_BASES[module.kind]}"`,
      'Attribute VB_GlobalNameSpace = False',
      'Attribute VB_Creatable = False',
      'Attribute VB_PredeclaredId = True',
      'Attribute VB_Exposed = True',
      'Attribute VB_TemplateDerived = False',
      'Attribute VB_Customizable = True',
    )
  }
  const code = module.code.replace(/\r\n?/g, '\n').replace(/\n+$/, '')
  return `${lines.join('\r\n')}\r\n${code ? `${code.replace(/\n/g, '\r\n')}\r\n` : ''}`
}

/**
 * Builds a vbaProject.bin holding the given modules as source only. The
 * _VBA_PROJECT stream is written in the version-independent form the spec
 * requires on write (no performance cache), so Excel compiles the source
 * when it opens the file.
 */
export function buildVbaProject(modules: BuildModule[], options: { projectName?: string; projectId?: string } = {}): Uint8Array {
  const projectName = options.projectName ?? 'VBAProject'
  const projectId = options.projectId ?? '{9E394C0B-697E-4AEE-9FA6-446F51FB30DC}'
  const dir = new Writer()
  dir.record(0x0001, new Writer().u32(1).done()) // SysKind: Win32
  dir.record(0x004a, new Writer().u32(0x61).done()) // PROJECTCOMPATVERSION
  dir.record(0x0002, new Writer().u32(0x409).done())
  dir.record(0x0014, new Writer().u32(0x409).done())
  dir.record(0x0003, new Writer().u16(1252).done())
  dir.record(0x0004, cp1252(projectName))
  dir.record(0x0005, new Uint8Array()).record(0x0040, new Uint8Array())
  dir.record(0x0006, new Uint8Array()).record(0x003d, new Uint8Array())
  dir.record(0x0007, new Writer().u32(0).done())
  dir.record(0x0008, new Writer().u32(0).done())
  // PROJECTVERSION: Id, Reserved (4), VersionMajor, VersionMinor.
  dir.u16(0x0009).u32(4).u32(1).u16(0)
  dir.record(0x000c, new Uint8Array()).record(0x003c, new Uint8Array())
  // One reference: stdole (OLE Automation), as every Excel project has.
  const libid = cp1252('*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\System32\\stdole2.tlb#OLE Automation')
  dir.record(0x0016, cp1252('stdole')).record(0x003e, utf16le('stdole'))
  dir.u16(0x000d).u32(4 + libid.length + 6).u32(libid.length).raw(libid).u32(0).u16(0)
  dir.record(0x000f, new Writer().u16(modules.length).done())
  dir.record(0x0013, new Writer().u16(0xffff).done())
  const streams: Record<string, Uint8Array> = {}
  for (const module of modules) {
    dir.record(0x0019, cp1252(module.name)).record(0x0047, utf16le(module.name))
    dir.record(0x001a, cp1252(module.name)).record(0x0032, utf16le(module.name))
    dir.record(0x001c, new Uint8Array()).record(0x0048, new Uint8Array())
    dir.record(0x0031, new Writer().u32(0).done())
    dir.record(0x001e, new Writer().u32(0).done())
    dir.record(0x002c, new Writer().u16(0xffff).done())
    dir.record(module.kind === 'standard' ? 0x0021 : 0x0022, new Uint8Array())
    dir.record(0x002b, new Uint8Array())
    streams[`VBA/${module.name}`] = compress(cp1252(moduleSource(module)))
  }
  dir.record(0x0010, new Uint8Array())
  streams['VBA/dir'] = compress(dir.done())
  streams['VBA/_VBA_PROJECT'] = Uint8Array.from([0xcc, 0x61, 0xff, 0xff, 0x00, 0x00, 0x00])

  const lines = [`ID="${projectId}"`]
  for (const m of modules) lines.push(m.kind === 'standard' ? `Module=${m.name}` : `Document=${m.name}/&H00000000`)
  lines.push(
    `Name="${projectName}"`,
    'HelpContextID="0"',
    'VersionCompatible32="393222000"',
    `CMG="${encryptData(new Uint8Array(4), projectId, 0x07)}"`,
    `DPB="${encryptData(new Uint8Array(1), projectId, 0x0e)}"`,
    `GC="${encryptData(Uint8Array.from([0xff]), projectId, 0x15)}"`,
    '',
    '[Host Extender Info]',
    '&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000',
    '',
    '[Workspace]',
    ...modules.map((m) => `${m.name}=0, 0, 0, 0, C`),
  )
  streams.PROJECT = cp1252(`${lines.join('\r\n')}\r\n`)
  const wm = new Writer()
  for (const m of modules) wm.raw(cp1252(m.name)).raw(Uint8Array.of(0)).raw(utf16le(m.name)).u16(0)
  wm.u16(0)
  streams.PROJECTwm = wm.done()
  return writeCfb(streams)
}
