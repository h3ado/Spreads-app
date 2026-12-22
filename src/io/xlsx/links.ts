import { columnName, parseCell } from '../a1'
import { type CachedValue, type LinkBook, type LinkName, LINKS_RESOURCE, type LinksState, readLinks } from '../../links/model'
import { type ExternalReference, fileKey, fileToIndexForm, indexToFileForm } from '../../links/refs'
import type { ExportContext, ImportContext } from './context'
import { REL } from './package'
import { attr, attrNS, child, children, escapeXml, fragment, insertOrdered, NS, text, WORKBOOK_ORDER, xml } from './xml'

/**
 * References to other workbooks (Excel's external links), both ways.
 *
 * Import: each `xl/externalLinks/externalLinkN.xml` (in the order of the
 * workbook's `<externalReferences>`, which is what `[N]` in formulas counts)
 * gives the linked file (its `externalLinkPath` relationship), its sheet
 * names, defined names and the cached values Excel kept (`sheetDataSet`).
 * They become the `SHEET_LINKS_PLUGIN` link cache (src/links/model.ts), and
 * formulas are rewritten from `[1]Sheet1!A1` to `[Book2.xlsx]Sheet1!A1`, the
 * form the app shows and calculates (src/links).
 *
 * Export: the reverse. Formulas get `[N]` numbers in first-use order, and each
 * linked workbook gets an externalLink part with the cached values, so Excel
 * lists it under Data > Edit Links and shows the values before updating.
 */

const PART = 'External links'
const LINK_PATH_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath'
const LINK_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml'

function fileNameOf(target: string): string {
  let name = target.replace(/^.*[\\/]/, '')
  try {
    name = decodeURIComponent(name)
  } catch {
    // Not URI-encoded.
  }
  return name || target
}

function cachedValue(cell: Element): CachedValue {
  const raw = text(child(cell, 'v'))
  const type = attr(cell, 't') ?? 'n'
  if (!child(cell, 'v')) return null
  if (type === 'b') return raw === '1' || raw.toUpperCase() === 'TRUE'
  if (type === 'e') return { e: raw }
  if (type === 'n') {
    const n = Number(raw)
    return raw !== '' && Number.isFinite(n) ? n : raw
  }
  return raw
}

export async function importExternalLinks(ctx: ImportContext): Promise<void> {
  const root = ctx.workbookDoc?.documentElement
  const workbookRels = await ctx.pkg.rels(ctx.workbookPath)
  const ids = children(child(root, 'externalReferences'), 'externalReference').map((el) => attrNS(el, NS.r, 'id'))
  // Without <externalReferences>, the relationship order is the best guess.
  const rels = ids.length
    ? ids.map((id) => workbookRels.find((rel) => rel.id === id) ?? null)
    : workbookRels.filter((rel) => rel.type === REL.externalLink)
  if (!rels.length) return
  const books: LinkBook[] = []
  const byIndex = new Map<number, string>()
  for (const [i, rel] of rels.entries()) {
    if (!rel || rel.type !== REL.externalLink) continue
    const doc = await ctx.pkg.xml(rel.target)
    const book = child(doc?.documentElement, 'externalBook')
    if (!book) {
      ctx.report.dropped(PART, 'A link that is not to a workbook (DDE or OLE) was left out')
      continue
    }
    const pathRel = await ctx.pkg.rel(rel.target, attrNS(book, NS.r, 'id'))
    const target = pathRel?.target ?? ''
    const file = fileNameOf(target) || `Link${i + 1}.xlsx`
    const sheetNames = children(child(book, 'sheetNames'), 'sheetName').map((el) => attr(el, 'val') ?? '')
    const names: LinkName[] = children(child(book, 'definedNames'), 'definedName').map((el) => {
      const sheetId = attr(el, 'sheetId')
      return {
        name: attr(el, 'name') ?? '',
        refersTo: attr(el, 'refersTo') ?? '',
        ...(sheetId !== null && sheetNames[Number(sheetId)] ? { sheet: sheetNames[Number(sheetId)] } : {}),
      }
    }).filter((n) => n.name)
    const sheets = sheetNames.map((name) => ({ name, cells: {} as Record<string, CachedValue> }))
    for (const data of children(child(book, 'sheetDataSet'), 'sheetData')) {
      const sheet = sheets[Number(attr(data, 'sheetId'))]
      if (!sheet) continue
      for (const row of children(data, 'row')) {
        for (const cell of children(row, 'cell')) {
          const address = attr(cell, 'r')
          if (address && parseCell(address)) sheet.cells[address.toUpperCase()] = cachedValue(cell)
        }
      }
    }
    const linkBook: LinkBook = { id: `link-${books.length + 1}`, file, ...(target ? { target } : {}), status: 'cached', sheets, ...(names.length ? { names } : {}) }
    books.push(linkBook)
    byIndex.set(i + 1, file)
  }
  if (!books.length) return

  // Formulas and names: [1]Sheet1!A1 -> [Book2.xlsx]Sheet1!A1.
  const fileOf = (index: number) => byIndex.get(index) ?? null
  for (const sheet of ctx.sheets) {
    for (const row of Object.values(sheet.data.cellData ?? {})) {
      for (const cell of Object.values(row ?? {}) as Array<{ f?: string | null } | null>) {
        if (cell && typeof cell.f === 'string' && cell.f.includes('[')) cell.f = indexToFileForm(cell.f, fileOf)
      }
    }
  }
  const names = ctx.resources.SHEET_DEFINED_NAME_PLUGIN as Record<string, { formulaOrRefString?: string }> | undefined
  for (const name of Object.values(names ?? {})) {
    if (name?.formulaOrRefString?.includes('[')) name.formulaOrRefString = indexToFileForm(name.formulaOrRefString, fileOf)
  }
  ctx.resources[LINKS_RESOURCE] = { version: 1, books } satisfies LinksState
  ctx.report.info(PART, `${books.length} link(s) to other workbooks: formulas calculate from the values Excel saved with the file; use Data > Workbook Links > Update Values to read the linked files`)
}

/**
 * Numbers the linked workbooks as formulas are written: `formula()` is given to the cell
 * writer before `exportExternalLinks` writes the parts.
 */
export class LinkExport {
  private readonly order: string[] = []
  private readonly seen = new Map<string, { file: string; sheets: Set<string> }>()
  readonly state: LinksState

  constructor(resources: Record<string, unknown>) {
    this.state = readLinks(resources[LINKS_RESOURCE])
  }

  private indexOf = (ref: ExternalReference): number => {
    const key = fileKey(ref.file)
    let entry = this.seen.get(key)
    if (!entry) {
      entry = { file: ref.file, sheets: new Set() }
      this.seen.set(key, entry)
      this.order.push(key)
    }
    if (ref.sheet) entry.sheets.add(ref.sheet)
    return this.order.indexOf(key) + 1
  }

  /** The formula as Excel stores it (`[1]Sheet1!A1`). */
  formula(text: string): string {
    return fileToIndexForm(text, this.indexOf)
  }

  get count(): number {
    return this.order.length
  }

  /** Linked workbooks in index order, with the sheets formulas use. */
  books(): Array<{ index: number; file: string; sheets: Set<string>; book: LinkBook | undefined }> {
    return this.order.map((key, i) => {
      const entry = this.seen.get(key)!
      return { index: i + 1, file: entry.file, sheets: entry.sheets, book: this.state.books.find((b) => fileKey(b.file) === key) }
    })
  }
}

function cellXml(address: string, value: CachedValue): string {
  if (value === null || value === undefined) return ''
  if (typeof value === 'number') return xml('cell', { r: address }, `<v>${value}</v>`)
  if (typeof value === 'boolean') return xml('cell', { r: address, t: 'b' }, `<v>${value ? 1 : 0}</v>`)
  if (typeof value === 'object') return xml('cell', { r: address, t: 'e' }, `<v>${escapeXml(value.e)}</v>`)
  return xml('cell', { r: address, t: 'str' }, `<v>${escapeXml(value)}</v>`)
}

export async function exportExternalLinks(ctx: ExportContext, links: LinkExport): Promise<void> {
  const books = links.books()
  const unused = links.state.books.filter((book) => !books.some((b) => b.book === book))
  if (unused.length) ctx.report.info(PART, `${unused.length} link(s) no formula uses any more were left out`)
  if (!books.length) return
  const references: string[] = []
  for (const { file, sheets: used, book } of books) {
    const part = ctx.pkg.freePath((n) => `xl/externalLinks/externalLink${n}.xml`)
    // Sheet names: the cached ones, then any a formula uses that the cache lacks.
    const sheetNames = [...(book?.sheets.map((s) => s.name) ?? [])]
    for (const name of used) if (!sheetNames.some((s) => s.toLowerCase() === name.toLowerCase())) sheetNames.push(name)
    if (!sheetNames.length) sheetNames.push('Sheet1')
    const sheetData = (book?.sheets ?? []).map((sheet) => {
      const rows = new Map<number, Array<{ column: number; markup: string }>>()
      for (const [address, value] of Object.entries(sheet.cells)) {
        const at = parseCell(address)
        const markup = at ? cellXml(`${columnName(at.column)}${at.row + 1}`, value) : ''
        if (!at || !markup) continue
        const row = rows.get(at.row) ?? []
        row.push({ column: at.column, markup })
        rows.set(at.row, row)
      }
      const body = [...rows.entries()].sort(([a], [b]) => a - b)
        .map(([r, cells]) => xml('row', { r: r + 1 }, ...cells.sort((a, b) => a.column - b.column).map((c) => c.markup)))
      return xml('sheetData', { sheetId: sheetNames.indexOf(sheet.name) }, ...body)
    })
    const names = (book?.names ?? []).map((n) => xml('definedName', { name: n.name, refersTo: n.refersTo, sheetId: n.sheet !== undefined && sheetNames.indexOf(n.sheet) >= 0 ? sheetNames.indexOf(n.sheet) : undefined }))
    const target = book?.target ?? encodeURI(file)
    const relId = await ctx.pkg.addRel(part, LINK_PATH_REL, target, true)
    ctx.pkg.setText(part, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${xml('externalLink', { xmlns: NS.main, 'xmlns:r': NS.r },
      xml('externalBook', { 'r:id': relId },
        xml('sheetNames', {}, ...sheetNames.map((name) => xml('sheetName', { val: name }))),
        names.length ? xml('definedNames', {}, ...names) : '',
        sheetData.length ? xml('sheetDataSet', {}, ...sheetData) : ''))}`)
    await ctx.pkg.addOverride(part, LINK_CONTENT_TYPE)
    references.push(await ctx.pkg.addRel(ctx.workbookPath, REL.externalLink, part))
  }
  const root = ctx.workbookDoc.documentElement
  const [el] = fragment(ctx.workbookDoc, xml('externalReferences', {}, ...references.map((id) => xml('externalReference', { 'r:id': id }))), { r: NS.r })
  insertOrdered(root, el, WORKBOOK_ORDER)
  ctx.report.info(PART, `${books.length} link(s) to other workbooks were written with their cached values; Excel lists them under Data > Edit Links`)
}
