import { DOMParser } from '@xmldom/xmldom'
import JSZip from 'jszip'
import { expect } from 'vitest'
import type { NotebookSnapshot } from '../../src/notebook/export'
import type { PDocument, PTable } from '../../src/present/model'

export const PNG_1PX = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='
export const HOSTILE = '<img src=x onerror=alert(1)> & "quotes" \u0001'

export function sampleTable(): PTable {
  return {
    header: true,
    widths: [120, 70, 70],
    rows: [
      [{ text: 'Line', kind: 'text', bold: true, fill: '#D9E1F2', borders: { bottom: { style: 1, color: '#000000' } } }, { text: 'FY24', kind: 'text' }, { text: 'FY25', kind: 'text' }],
      [{ text: HOSTILE, kind: 'text', color: 'red; background:url(x)' }, { text: '1.2M', kind: 'number' }, { text: '(0.3M)', kind: 'number', color: '#FF0000' }],
      [{ text: 'Merged', kind: 'text', colSpan: 2, rowSpan: 2 }, { text: '', kind: 'empty', covered: true }, { text: '5.0%', kind: 'number' }],
      [{ text: '', kind: 'empty', covered: true }, { text: '', kind: 'empty', covered: true }, { text: '7', kind: 'number' }],
      [{ text: 'Total', kind: 'text', bold: true, borders: { top: { style: 1, color: '#000' }, bottom: { style: 7, color: '#000' } } }, { text: '1,234', kind: 'number', bold: true }, { text: '-', kind: 'number' }],
    ],
  }
}

export function sampleDocument(png: Uint8Array): PDocument {
  return {
    title: 'Q3 Board Report',
    subtitle: 'Draft',
    company: 'Acme & Co <Ltd>',
    date: new Date(Date.UTC(2026, 11, 15)),
    sections: [
      { title: 'Summary', blocks: [{ type: 'paragraph', runs: [{ text: 'Revenue grew ' }, { text: '12%', bold: true }] }, { type: 'list', ordered: false, items: [[{ text: 'One' }], [{ text: 'Two' }]] }, { type: 'metric', label: 'EBITDA', value: '$4.2M' }] },
      { title: 'Financials', blocks: [{ type: 'table', table: sampleTable(), caption: 'P&L' }, { type: 'image', png, width: 300, height: 150, alt: 'Chart: Revenue' }] },
    ],
  }
}

export function sampleNotebook(sections = 3, rowsPerSection = 4): NotebookSnapshot {
  const blocks: NotebookSnapshot['blocks'] = [
    { block: { id: 'intro', type: 'text', text: 'Opening remarks before any heading.' }, result: { kind: 'text', values: [] } },
  ]
  for (let s = 1; s <= sections; s++) {
    blocks.push({ block: { id: `h${s}`, type: 'text', text: `# Section ${s}\n\nText of section ${s} with {{=A1}}.` }, result: { kind: 'text', values: [{ text: `${s * 100}`, kind: 'number' }] } })
    blocks.push({
      block: { id: `r${s}`, type: 'range', ref: 'A1:B4', title: `Table ${s}`, maxRows: 25 },
      result: { kind: 'table', table: { source: 'Sheet1!A1:B4', header: true, columns: 2, totalRows: rowsPerSection, rows: Array.from({ length: rowsPerSection }, (_v, i) => [{ text: i ? `Row ${i}` : 'Name', kind: 'text' as const }, { text: i ? `${i},000` : 'Value', kind: i ? 'number' as const : 'text' as const }]) } },
    })
  }
  blocks.push({ block: { id: 'c', type: 'chart', chartId: '', ref: 'A1:B4', chartType: 'column', title: 'Revenue', height: 320 }, result: undefined, image: PNG_1PX })
  return { title: 'Board Notebook', workbook: 'Model.sheet', blocks, date: new Date(Date.UTC(2026, 11, 15)) }
}

/** Parses XML strictly: any warning or error fails the test. */
export function parseXml(name: string, text: string): Document {
  const problems: string[] = []
  const doc = new DOMParser({ onError: (level: string, message: string) => problems.push(`${level}: ${message}`) }).parseFromString(text, 'application/xml') as unknown as Document
  expect(problems, name).toEqual([])
  return doc
}

export async function unzip(bytes: Uint8Array): Promise<Map<string, string | Uint8Array>> {
  const zip = await JSZip.loadAsync(bytes)
  const out = new Map<string, string | Uint8Array>()
  for (const [name, file] of Object.entries(zip.files)) {
    if (file.dir) continue
    out.set(name, /\.(xml|rels)$/.test(name) ? await file.async('string') : await file.async('uint8array'))
  }
  return out
}

/** Every relationship target resolves to a part; every part has a content type. */
export function checkPackage(parts: Map<string, string | Uint8Array>): void {
  const types = parseXml('[Content_Types].xml', parts.get('[Content_Types].xml') as string)
  const defaults = new Set([...types.getElementsByTagName('Default')].map((el) => el.getAttribute('Extension')!.toLowerCase()))
  const overrides = new Set([...types.getElementsByTagName('Override')].map((el) => el.getAttribute('PartName')!.slice(1)))
  for (const name of parts.keys()) {
    if (name === '[Content_Types].xml') continue
    const ext = name.split('.').pop()!.toLowerCase()
    expect(overrides.has(name) || defaults.has(ext), `content type of ${name}`).toBe(true)
  }
  for (const name of overrides) expect(parts.has(name), `override ${name} exists`).toBe(true)
  for (const [name, content] of parts) {
    if (typeof content !== 'string') continue
    const doc = parseXml(name, content)
    if (!name.endsWith('.rels')) continue
    const base = name.replace(/_rels\/[^/]*\.rels$/, '')
    for (const rel of [...doc.getElementsByTagName('Relationship')]) {
      if (rel.getAttribute('TargetMode') === 'External') continue
      const target = rel.getAttribute('Target')!
      const parts2 = (base + target).split('/')
      const resolved: string[] = []
      for (const p of parts2) {
        if (p === '..') resolved.pop()
        else if (p && p !== '.') resolved.push(p)
      }
      expect(parts.has(resolved.join('/')), `${name}: ${target}`).toBe(true)
    }
  }
}
