/**
 * Shared pieces of the hand-written Office Open XML packages (.pptx and .docx):
 * text escaping, units, the package-level parts (content types, relationships,
 * document properties) and an Office theme. JSZip (already used for .xlsx) zips
 * them; nothing else is needed.
 *
 * Every piece of text that comes from a workbook goes through `xmlText`/`xmlAttr`:
 * markup characters are escaped and characters XML 1.0 cannot hold (control
 * characters, lone surrogates, U+FFFE/U+FFFF) are removed, so a hostile cell such
 * as `<img onerror=…>` arrives in Office as the literal text.
 */
import JSZip from 'jszip'

export const NS = {
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  p: 'http://schemas.openxmlformats.org/presentationml/2006/main',
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
  rels: 'http://schemas.openxmlformats.org/package/2006/relationships',
  ct: 'http://schemas.openxmlformats.org/package/2006/content-types',
} as const

const REL_BASE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
export const REL = {
  officeDocument: `${REL_BASE}/officeDocument`,
  core: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
  app: `${REL_BASE}/extended-properties`,
  slideMaster: `${REL_BASE}/slideMaster`,
  slideLayout: `${REL_BASE}/slideLayout`,
  slide: `${REL_BASE}/slide`,
  theme: `${REL_BASE}/theme`,
  presProps: `${REL_BASE}/presProps`,
  viewProps: `${REL_BASE}/viewProps`,
  tableStyles: `${REL_BASE}/tableStyles`,
  image: `${REL_BASE}/image`,
  styles: `${REL_BASE}/styles`,
  settings: `${REL_BASE}/settings`,
  footer: `${REL_BASE}/footer`,
  header: `${REL_BASE}/header`,
} as const

export const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'

/** Removes characters XML 1.0 cannot contain. */
export function xmlSafe(text: string): string {
  return String(text ?? '')
    // eslint-disable-next-line no-control-regex
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, '')
    .replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g, '')
}

export function xmlText(text: string): string {
  return xmlSafe(text).replace(/[&<>]/g, (ch) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[ch]!)
}

export function xmlAttr(text: string): string {
  return xmlSafe(text).replace(/[&<>"'\r\n\t]/g, (ch) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;', '\r': '&#13;', '\n': '&#10;', '\t': '&#9;' })[ch]!)
}

/** A font name for a typeface attribute: name characters only. */
export function fontName(family: string | undefined, fallback = 'Calibri'): string {
  const name = String(family ?? '').replace(/[^\p{L}\p{N} _.-]/gu, '').trim().slice(0, 31)
  return name || fallback
}

/** English Metric Units: 12,700 per point. */
export const emu = (points: number) => Math.max(0, Math.round(points * 12700))
/** Twentieths of a point (Word). */
export const twips = (points: number) => Math.max(0, Math.round(points * 20))

export interface Relationship {
  id: string
  type: string
  target: string
}

export function relsXml(rels: Relationship[]): string {
  return `${XML_HEAD}<Relationships xmlns="${NS.rels}">${rels.map((r) => `<Relationship Id="${xmlAttr(r.id)}" Type="${r.type}" Target="${xmlAttr(r.target)}"/>`).join('')}</Relationships>`
}

export function contentTypesXml(overrides: Array<[part: string, type: string]>, defaults: Array<[ext: string, type: string]> = []): string {
  const base: Array<[string, string]> = [['rels', 'application/vnd.openxmlformats-package.relationships+xml'], ['xml', 'application/xml'], ['png', 'image/png'], ...defaults]
  return `${XML_HEAD}<Types xmlns="${NS.ct}">${base.map(([ext, type]) => `<Default Extension="${ext}" ContentType="${type}"/>`).join('')}${overrides.map(([part, type]) => `<Override PartName="${xmlAttr(part)}" ContentType="${type}"/>`).join('')}</Types>`
}

export const CT = {
  core: 'application/vnd.openxmlformats-package.core-properties+xml',
  app: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
  theme: 'application/vnd.openxmlformats-officedocument.theme+xml',
} as const

const w3cdtf = (date: Date) => date.toISOString().replace(/\.\d{3}Z$/, 'Z')

export function coreXml(title: string, date: Date): string {
  return `${XML_HEAD}<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${xmlText(title)}</dc:title><dc:creator>Spreadsheet</dc:creator><cp:lastModifiedBy>Spreadsheet</cp:lastModifiedBy><dcterms:created xsi:type="dcterms:W3CDTF">${w3cdtf(date)}</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">${w3cdtf(date)}</dcterms:modified></cp:coreProperties>`
}

export function appXml(extra = ''): string {
  return `${XML_HEAD}<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><Application>Spreadsheet</Application>${extra}</Properties>`
}

/** A complete Office theme (colour, font and format schemes) with Calibri fonts and the Office palette. */
export function themeXml(): string {
  const colors: Array<[string, string]> = [['accent1', '4472C4'], ['accent2', 'ED7D31'], ['accent3', 'A5A5A5'], ['accent4', 'FFC000'], ['accent5', '5B9BD5'], ['accent6', '70AD47'], ['hlink', '0563C1'], ['folHlink', '954F72']]
  const solid = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
  return `${XML_HEAD}<a:theme xmlns:a="${NS.a}" name="Office Theme"><a:themeElements>`
    + '<a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>'
    + colors.map(([name, hex]) => `<a:${name}><a:srgbClr val="${hex}"/></a:${name}>`).join('') + '</a:clrScheme>'
    + '<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>'
    + `<a:fmtScheme name="Office"><a:fillStyleLst>${solid}${solid}${solid}</a:fillStyleLst>`
    + `<a:lnStyleLst>${[6350, 12700, 19050].map((w) => `<a:ln w="${w}" cap="flat" cmpd="sng" algn="ctr">${solid}<a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>`).join('')}</a:lnStyleLst>`
    + '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>'
    + `<a:bgFillStyleLst>${solid}${solid}${solid}</a:bgFillStyleLst></a:fmtScheme>`
    + '</a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>'
}

/** Zips parts ([Content_Types].xml first, as Office writes it). */
export async function zipParts(parts: Map<string, string | Uint8Array>): Promise<Uint8Array> {
  const zip = new JSZip()
  const order = [...parts.keys()].sort((a, b) => (a === '[Content_Types].xml' ? -1 : b === '[Content_Types].xml' ? 1 : 0))
  for (const name of order) zip.file(name, parts.get(name)!, { date: new Date(Date.UTC(2026, 0, 1)) })
  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', mimeType: 'application/zip' })
}
