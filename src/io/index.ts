import type { IWorkbookData } from '@univerjs/presets'
import { sanitizeWorkbookStyles } from '../security/css-color'
import { sanitizeDrawingSources } from '../security/urls'
import { branchesOfSnapshot, lineName } from '../branches/model'
import { branchSnapshotsJson, branchSnapshotsToEmbed, clearEmbeddedSnapshots, stashEmbeddedSnapshots } from './branch-embed'
import { FileReport } from './xlsx/report'
import type { XlsxExportOptions } from './xlsx'

// The Excel converters are large, so they are loaded only when such a file is actually read or written.
const loadXlsx = () => import('./xlsx')
const loadLegacy = () => import('./legacy')
const loadCrypto = () => import('./crypto')
const loadEncrypt = () => import('./encrypt')
const loadCsv = () => import('./csv')
const loadOds = () => import('./ods')
const loadTables = () => import('./tables')

export { FileReport, formatReportItem, type ReportItem } from './xlsx/report'
export { PasswordRequiredError, WrongPasswordError } from './errors'

export type FileFormat = 'sheet' | 'xlsx' | 'csv' | 'ods'
/** Formats that can be opened but not written: read through the legacy reader. */
export type ImportOnlyFormat = 'xls' | 'xlsb'

/** Native file extension. The file is JSON holding the complete workbook, including features xlsx cannot carry yet. */
export const NATIVE_EXTENSION = 'sheet'
const NATIVE_APP_ID = 'spreadsheet-app'
const NATIVE_FORMAT_VERSION = 1

interface NativeFile {
  app: typeof NATIVE_APP_ID
  formatVersion: number
  workbook: IWorkbookData
  /** Workbook branch snapshots (src/io/branch-embed.ts); optional, ignored by older readers. */
  branchSnapshots?: unknown
}

export function formatOf(fileName: string): FileFormat | null {
  const ext = fileName.toLowerCase().split('.').pop()
  if (ext === NATIVE_EXTENSION) return 'sheet'
  if (ext === 'xlsx' || ext === 'xlsm') return 'xlsx'
  if (ext === 'csv' || ext === 'tsv' || ext === 'txt') return 'csv'
  if (ext === 'ods') return 'ods'
  return null
}

/** Excel 97-2003 and Excel binary workbooks: opened, never written. */
export function importOnlyFormatOf(fileName: string): ImportOnlyFormat | null {
  const ext = fileName.toLowerCase().split('.').pop()
  if (ext === 'xls' || ext === 'xlsb') return ext
  return null
}

export function baseName(fileName: string): string {
  return fileName.replace(/\.[^.]+$/, '')
}

const isZip = (bytes: Uint8Array) => bytes[0] === 0x50 && bytes[1] === 0x4b
/** Compound File Binary (OLE2): legacy .xls, and also every password-protected .xlsx. */
const isCompoundFile = (bytes: Uint8Array) => bytes.length > 8 && bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0

export interface DecodeOptions {
  /** Filled with what the import dropped or approximated. */
  report?: FileReport
  /**
   * Password for an encrypted workbook. Used in memory for this call only; never
   * stored or logged. Without it an encrypted file throws PasswordRequiredError.
   */
  password?: string
}

/** Reads a file of any supported format into workbook data. */
export async function decodeFile(fileName: string, bytes: Uint8Array, options: DecodeOptions = {}): Promise<Partial<IWorkbookData>> {
  const report = options.report ?? new FileReport()
  const format = formatOf(fileName)
  const legacy = importOnlyFormatOf(fileName)
  const name = baseName(fileName)

  if ((format === 'xlsx' || legacy) && isCompoundFile(bytes)) {
    const crypto = await loadCrypto()
    if (crypto.isEncryptedPackage(bytes)) {
      const plain = await crypto.decryptPackage(bytes, options.password)
      report.info('Security', 'The file was password-protected; it was decrypted in memory. The password is not kept: Export › Excel workbook with password… encrypts a copy again.')
      return decodeFile(`${name}.xlsx`, plain, { ...options, report, password: undefined })
    }
    // An .xls renamed to .xlsx: read it as what it is.
    return (await loadLegacy()).legacyToWorkbook(bytes, name, 'xls', report)
  }
  if (format === 'xlsx') return (await loadXlsx()).xlsxToWorkbook(bytes, name, { report })
  if (legacy) {
    // A real .xlsx saved with an .xls name opens as .xlsx: Excel does the same.
    if (legacy === 'xls' && isZip(bytes)) return (await loadXlsx()).xlsxToWorkbook(bytes, name, { report })
    return (await loadLegacy()).legacyToWorkbook(bytes, name, legacy, report)
  }
  if (format === 'ods') {
    // A flat .fods (plain XML) or something else renamed: the open-source reader copes with more variants.
    if (!isZip(bytes)) return (await loadLegacy()).legacyToWorkbook(bytes, name, 'ods', report)
    return (await loadOds()).odsToWorkbook(bytes, name, report)
  }
  if (format === 'csv') return (await loadCsv()).csvToWorkbook(bytes, name)
  if (format === 'sheet') {
    const parsed = JSON.parse(new TextDecoder().decode(bytes)) as Partial<NativeFile>
    if (parsed.app !== NATIVE_APP_ID || !parsed.workbook) throw new Error('This file is not a valid spreadsheet file.')
    if ((parsed.formatVersion ?? 0) > NATIVE_FORMAT_VERSION) {
      throw new Error('This file was saved by a newer version of the app.')
    }
    // Colours in a file are untrusted text that later reaches HTML and CSS: plain colours only (src/security/css-color.ts).
    // So are picture addresses: only embedded pictures and the app's own files load (src/security/urls.ts).
    sanitizeDrawingSources(parsed.workbook)
    // Branch snapshots embedded next to the workbook are cleaned the same way and kept for the branches feature.
    if (parsed.branchSnapshots) {
      stashEmbeddedSnapshots(parsed.branchSnapshots, (workbook) => {
        sanitizeDrawingSources(workbook as Partial<IWorkbookData>)
        sanitizeWorkbookStyles(workbook as Partial<IWorkbookData>)
      })
    } else clearEmbeddedSnapshots()
    return sanitizeWorkbookStyles(parsed.workbook)
  }
  throw new Error(`Unsupported file type: ${fileName}`)
}

export interface EncodeOptions extends XlsxExportOptions {
  /** Sheet to write when the format holds only one sheet (CSV). */
  activeSheetId?: string
  /** Markdown/HTML: the sheets as displayed (formatted text and styles), read from the live grid. */
  tables?: import('./tables').SheetTable[]
  /**
   * .xlsx/.xlsm only: encrypt the file with this password (Agile encryption, src/io/encrypt.ts).
   * Used in memory for this call only; never stored, logged or written to the report.
   */
  password?: string
}

/** Formats Export can write: the workbook formats, a macro-enabled Excel workbook, and Markdown/HTML tables. */
export type ExportFormat = FileFormat | 'xlsm' | 'md' | 'html'

/** Writes workbook data in the requested format. */
export async function encodeFile(format: ExportFormat, workbook: IWorkbookData, options: EncodeOptions = {}): Promise<Uint8Array> {
  if (format !== 'sheet' && options.report) {
    // Branches (src/branches) live only in the native format.
    const branches = branchesOfSnapshot(workbook)
    if (branches.branches.length) {
      if (format === 'xlsx' || format === 'xlsm') options.report.info('Branches', `Branch snapshots are saved only in .sheet files: the .${format} holds the current branch ("${lineName(branches, branches.current)}") and the branch list`)
      else options.report.info('Branches', `Branches are not saved in .${format === 'md' ? 'md' : format}: only the current branch ("${lineName(branches, branches.current)}") was exported`)
    }
  }
  if (format === 'xlsx' || format === 'xlsm') {
    const { password, ...rest } = options
    const plain = await (await loadXlsx()).workbookToXlsx(workbook, format === 'xlsm' ? { ...rest, macroEnabled: true } : rest)
    if (!password) return plain
    const encrypted = await (await loadEncrypt()).encryptPackage(plain, password)
    options.report?.info('Security', 'The workbook was encrypted with a password (Agile encryption: AES-256, SHA-512, 100,000 rounds). The password is not kept anywhere: without it the file cannot be opened, here or in Excel.')
    return encrypted
  }
  if (format === 'csv') {
    const sheetId = options.activeSheetId ?? workbook.sheetOrder[0]
    return (await loadCsv()).sheetToCsv(workbook.sheets[sheetId] ?? {}, { styles: workbook.styles, spilled: options.spills?.[sheetId]?.cells })
  }
  if (format === 'ods') return (await loadOds()).workbookToOds(workbook, options.report ?? new FileReport())
  if (format === 'md' || format === 'html') {
    if (!options.tables) throw new Error('Markdown and HTML export need the live workbook.')
    const tables = await loadTables()
    const text = format === 'md' ? tables.sheetsToMarkdown(options.tables) : tables.sheetsToHtmlDocument(options.tables, workbook.name || 'Workbook')
    return new TextEncoder().encode(text)
  }
  const json = JSON.stringify(workbook)
  const snapshots = await branchSnapshotsToEmbed(workbook)
  return snapshots ? new TextEncoder().encode(`{"app":${JSON.stringify(NATIVE_APP_ID)},"formatVersion":${NATIVE_FORMAT_VERSION},"workbook":${json}${branchSnapshotsJson(snapshots)}}`) : encodeNativeJson(json)
}

/**
 * The native .sheet file for a workbook already serialised as JSON (a stored version's `data`):
 * byte for byte what Save writes for the same workbook (`JSON.stringify` of
 * `{ app, formatVersion, workbook }`), without parsing it again. Backups (src/backup) use it.
 */
export function encodeNativeJson(workbookJson: string): Uint8Array {
  return new TextEncoder().encode(`{"app":${JSON.stringify(NATIVE_APP_ID)},"formatVersion":${NATIVE_FORMAT_VERSION},"workbook":${workbookJson}}`)
}

/** The app id and newest format version a native file carries (for checks that do not import the whole reader). */
export const NATIVE_FILE = { app: NATIVE_APP_ID, formatVersion: NATIVE_FORMAT_VERSION } as const
