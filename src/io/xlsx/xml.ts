/**
 * XML helpers for reading and patching OOXML parts.
 *
 * The browser's own DOMParser/XMLSerializer do the work. Node (where the unit
 * tests run) has neither, so there `@xmldom/xmldom` stands in; it is imported
 * on demand and never loaded in the browser. Only DOM Level 2 calls are used
 * (getElementsByTagNameNS, childNodes, getAttribute...) because that is what
 * both implementations share.
 */

export const NS = {
  main: 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
  rel: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  pkgRel: 'http://schemas.openxmlformats.org/package/2006/relationships',
  contentTypes: 'http://schemas.openxmlformats.org/package/2006/content-types',
  mc: 'http://schemas.openxmlformats.org/markup-compatibility/2006',
  x14: 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main',
  xm: 'http://schemas.microsoft.com/office/excel/2006/main',
  x14ac: 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac',
  xdr: 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  c: 'http://schemas.openxmlformats.org/drawingml/2006/chart',
  cx: 'http://schemas.microsoft.com/office/drawing/2014/chartex',
  r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  threaded: 'http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments',
  vml: 'urn:schemas-microsoft-com:vml',
  office: 'urn:schemas-microsoft-com:office:office',
  excel: 'urn:schemas-microsoft-com:office:excel',
} as const

interface DomImpl {
  parse(text: string): Document
  serialize(node: Node): string
}

let impl: DomImpl | null = null

/** Must be awaited once before any other call in this module. */
export async function ensureDom(): Promise<void> {
  if (impl) return
  if (typeof DOMParser !== 'undefined' && typeof XMLSerializer !== 'undefined') {
    const parser = new DOMParser()
    const serializer = new XMLSerializer()
    impl = {
      parse: (text) => parser.parseFromString(text, 'application/xml'),
      serialize: (node) => serializer.serializeToString(node),
    }
    return
  }
  const xmldom = await import('@xmldom/xmldom')
  const serializer = new xmldom.XMLSerializer()
  impl = {
    // xmldom reports malformed input through onError; a damaged part is treated as missing by callers.
    parse: (text) => new xmldom.DOMParser({ onError: () => {} }).parseFromString(text, 'application/xml') as unknown as Document,
    serialize: (node) => serializer.serializeToString(node as never),
  }
}

function dom(): DomImpl {
  if (!impl) throw new Error('ensureDom() was not awaited.')
  return impl
}

/** Parses XML text. Returns null for text that is not well-formed XML. */
export function parseXml(text: string): Document | null {
  // Some writers put a byte-order mark in front of the declaration.
  const doc = dom().parse(text.replace(/^﻿/, ''))
  const root = doc.documentElement
  if (!root || root.localName === 'parsererror' || doc.getElementsByTagName('parsererror').length) return null
  return doc
}

export function serializeXml(doc: Document): string {
  const text = dom().serialize(doc)
  return text.startsWith('<?xml') ? text : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${text}`
}

/** One element as XML text, without a declaration and without the default-namespace declaration. */
export function serializeNode(el: Element): string {
  return dom().serialize(el).replace(/ xmlns="[^"]*"/, '')
}

export function isElement(node: Node | null | undefined): node is Element {
  return !!node && node.nodeType === 1
}

/** Element children, optionally only those with a given local name (namespace-agnostic). */
export function children(el: Element | Document | null | undefined, localName?: string): Element[] {
  if (!el) return []
  const out: Element[] = []
  const nodes = el.childNodes
  for (let i = 0; i < nodes.length; i++) {
    const node = nodes[i]
    if (isElement(node) && (!localName || node.localName === localName)) out.push(node)
  }
  return out
}

export function child(el: Element | Document | null | undefined, localName: string): Element | null {
  if (!el) return null
  const nodes = el.childNodes
  for (let i = 0; i < nodes.length; i++) {
    const node = nodes[i]
    if (isElement(node) && node.localName === localName) return node
  }
  return null
}

/** Follows a path of local names, e.g. path(chart, 'plotArea', 'catAx'). */
export function path(el: Element | Document | null | undefined, ...names: string[]): Element | null {
  let current: Element | Document | null | undefined = el
  for (const name of names) {
    current = child(current, name)
    if (!current) return null
  }
  return current as Element | null
}

/** All descendants with a local name, in document order. */
export function descendants(el: Element | Document | null | undefined, localName: string): Element[] {
  if (!el) return []
  const list = el.getElementsByTagNameNS('*', localName)
  const out: Element[] = []
  for (let i = 0; i < list.length; i++) out.push(list[i])
  return out
}

export function attr(el: Element | null | undefined, name: string): string | null {
  if (!el) return null
  // getAttribute returns '' for missing attributes in some implementations.
  return el.hasAttribute(name) ? el.getAttribute(name) : null
}

/** Attribute in a namespace, e.g. r:id. */
export function attrNS(el: Element | null | undefined, ns: string, localName: string): string | null {
  if (!el) return null
  return el.hasAttributeNS(ns, localName) ? el.getAttributeNS(ns, localName) : null
}

export function numAttr(el: Element | null | undefined, name: string): number | null {
  const value = attr(el, name)
  if (value === null || value === '') return null
  const n = Number(value)
  return Number.isFinite(n) ? n : null
}

/** xsd:boolean: "1"/"true" are true, "0"/"false" false, absent is the fallback. */
export function boolAttr(el: Element | null | undefined, name: string, fallback = false): boolean {
  const value = attr(el, name)
  if (value === null) return fallback
  return value === '1' || value === 'true'
}

/** The `val` attribute, which DrawingML uses for nearly every setting. */
export function val(el: Element | null | undefined): string | null {
  return attr(el, 'val')
}

export function text(el: Element | null | undefined): string {
  return el?.textContent ?? ''
}

export function escapeXml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    // Characters XML 1.0 cannot hold at all; Excel writes them as _xHHHH_.
    // eslint-disable-next-line no-control-regex
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, (c) => `_x${c.charCodeAt(0).toString(16).padStart(4, '0').toUpperCase()}_`)
}

/** Undoes Excel's _xHHHH_ escapes in shared strings and comments. */
export function unescapeOoxml(value: string): string {
  return value.replace(/_x([0-9A-Fa-f]{4})_/g, (_, hex: string) => String.fromCharCode(Number.parseInt(hex, 16)))
}

type AttrValue = string | number | boolean | null | undefined

/**
 * Builds XML text. Attributes that are null/undefined are left out; booleans become 1/0.
 * Children are already-built XML strings.
 */
export function xml(tag: string, attrs: Record<string, AttrValue> = {}, ...content: Array<string | null | undefined | false>): string {
  let out = `<${tag}`
  for (const [key, value] of Object.entries(attrs)) {
    if (value === null || value === undefined) continue
    const textValue = typeof value === 'boolean' ? (value ? '1' : '0') : String(value)
    out += ` ${key}="${escapeXml(textValue)}"`
  }
  const inner = content.filter((part): part is string => typeof part === 'string' && part !== '').join('')
  return inner ? `${out}>${inner}</${tag}>` : `${out}/>`
}

/** Text content element: <tag>escaped</tag>, with xml:space="preserve" when spaces would be lost. */
export function xmlText(tag: string, value: string, attrs: Record<string, AttrValue> = {}): string {
  const preserve = /^\s|\s$|\n/.test(value) ? { 'xml:space': 'preserve' } : {}
  const open = xml(tag, { ...attrs, ...preserve }).replace(/\/>$/, '>')
  return `${open}${escapeXml(value)}</${tag}>`
}

/**
 * Parses an XML fragment written with the given namespace declarations and returns its
 * top-level elements imported into `doc`, ready to insert.
 */
export function fragment(doc: Document, markup: string, namespaces: Record<string, string> = {}): Element[] {
  const decls = Object.entries({ '': NS.main, ...namespaces })
    .map(([prefix, uri]) => (prefix ? ` xmlns:${prefix}="${uri}"` : ` xmlns="${uri}"`))
    .join('')
  const parsed = parseXml(`<wrap${decls}>${markup}</wrap>`)
  if (!parsed) throw new Error('Internal error: generated XML is not well-formed.')
  return children(parsed.documentElement).map((el) => doc.importNode(el, true) as Element)
}

/**
 * Element order inside <worksheet> (CT_Worksheet). Excel refuses (and offers to
 * "repair") a sheet whose children are out of this order.
 */
export const WORKSHEET_ORDER = [
  'sheetPr', 'dimension', 'sheetViews', 'sheetFormatPr', 'cols', 'sheetData', 'sheetCalcPr', 'sheetProtection',
  'protectedRanges', 'scenarios', 'autoFilter', 'sortState', 'dataConsolidate', 'customSheetViews', 'mergeCells',
  'phoneticPr', 'conditionalFormatting', 'dataValidations', 'hyperlinks', 'printOptions', 'pageMargins', 'pageSetup',
  'headerFooter', 'rowBreaks', 'colBreaks', 'customProperties', 'cellWatches', 'ignoredErrors', 'smartTags', 'drawing',
  'legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls', 'webPublishItems', 'tableParts', 'extLst',
]

export const WORKBOOK_ORDER = [
  'fileVersion', 'fileSharing', 'workbookPr', 'workbookProtection', 'bookViews', 'sheets', 'functionGroups',
  'externalReferences', 'definedNames', 'calcPr', 'oleSize', 'customWorkbookViews', 'pivotCaches', 'smartTagPr',
  'smartTagTypes', 'webPublishing', 'fileRecoveryPr', 'webPublishObjects', 'extLst',
]

/**
 * Inserts `el` into `parent` at the position the schema order requires. Elements with
 * the same name that can repeat (conditionalFormatting) go after existing ones;
 * `replace` removes existing elements of that name first.
 */
export function insertOrdered(parent: Element, el: Element, order: readonly string[], replace = true): void {
  const name = el.localName
  if (replace) for (const existing of children(parent, name)) parent.removeChild(existing)
  const rank = order.indexOf(name)
  const next = children(parent).find((other) => order.indexOf(other.localName) > rank)
  if (next) parent.insertBefore(el, next)
  else parent.appendChild(el)
}

export function removeChildren(parent: Element, localName: string): void {
  for (const existing of children(parent, localName)) parent.removeChild(existing)
}
