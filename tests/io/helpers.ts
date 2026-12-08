import type { IWorkbookData, IWorksheetData } from '@univerjs/presets'
import { execFileSync, spawnSync } from 'node:child_process'
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import JSZip from 'jszip'
import { decodeFile, encodeFile, type EncodeOptions, FileReport } from '../../src/io/index'
import { ensureDom, parseXml } from '../../src/io/xlsx/xml'

export const FIXTURES = join(__dirname, '..', 'fixtures', 'xlsx')

export function fixtureBytes(name: string): Uint8Array {
  return new Uint8Array(readFileSync(join(FIXTURES, name)))
}

export interface Imported {
  workbook: Partial<IWorkbookData>
  report: FileReport
  sheet(name: string): Partial<IWorksheetData>
  resource<T = unknown>(name: string): T | undefined
}

export function wrap(workbook: Partial<IWorkbookData>, report: FileReport): Imported {
  return {
    workbook,
    report,
    sheet(name) {
      const found = Object.values(workbook.sheets ?? {}).find((sheet) => sheet?.name === name)
      if (!found) throw new Error(`No sheet ${name}`)
      return found
    },
    resource<T>(name: string) {
      const data = workbook.resources?.find((resource) => resource.name === name)?.data
      return data ? JSON.parse(data) as T : undefined
    },
  }
}

export async function importBytes(name: string, bytes: Uint8Array, password?: string): Promise<Imported> {
  const report = new FileReport()
  const workbook = await decodeFile(name, bytes, { report, password })
  return wrap(workbook, report)
}

export async function importFixture(name: string): Promise<Imported> {
  return importBytes(name, fixtureBytes(name))
}

/** Exports workbook data (a partial import result is completed with the fields export needs). */
export async function exportWorkbook(workbook: Partial<IWorkbookData>, report = new FileReport(), options: Omit<EncodeOptions, 'report'> = {}): Promise<Uint8Array> {
  const full = { id: 'wb', appVersion: '1', locale: 'enUS', styles: {}, ...workbook } as IWorkbookData
  return encodeFile('xlsx', full, { ...options, report })
}

/** Import -> export -> import. */
export async function roundTrip(imported: Imported, options: Omit<EncodeOptions, 'report'> = {}): Promise<Imported & { bytes: Uint8Array; exportReport: FileReport }> {
  const exportReport = new FileReport()
  const bytes = await exportWorkbook(imported.workbook, exportReport, options)
  return { ...(await importBytes('again.xlsx', bytes)), bytes, exportReport }
}

export async function readParts(bytes: Uint8Array): Promise<{ text(path: string): Promise<string>; xml(path: string): Promise<Document>; paths: string[] }> {
  await ensureDom()
  const zip = await JSZip.loadAsync(bytes)
  const text = async (path: string) => {
    const file = zip.file(path)
    if (!file) throw new Error(`No part ${path}`)
    return file.async('string')
  }
  return {
    paths: Object.keys(zip.files),
    text,
    xml: async (path) => {
      const doc = parseXml(await text(path))
      if (!doc) throw new Error(`${path} is not well-formed`)
      return doc
    },
  }
}

export const hasOpenpyxl = spawnSync('python3', ['-I', '-c', 'import openpyxl'], { stdio: 'ignore' }).status === 0

/**
 * Runs a Python snippet with openpyxl against a workbook. The snippet sees `path` and
 * must print one JSON document.
 */
export function openpyxl<T = unknown>(bytes: Uint8Array, snippet: string): T {
  const dir = mkdtempSync(join(tmpdir(), 'spreadsheet-xlsx-'))
  try {
    const path = join(dir, 'book.xlsx')
    writeFileSync(path, bytes)
    const script = `import json, sys, warnings\nwarnings.simplefilter('ignore')\nimport openpyxl\npath = sys.argv[1]\n${snippet}`
    return JSON.parse(execFileSync('python3', ['-I', '-c', script, path], { encoding: 'utf8' })) as T
  } finally {
    rmSync(dir, { recursive: true, force: true })
  }
}
