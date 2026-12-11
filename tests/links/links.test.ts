import type { Injector, IWorkbookData } from '@univerjs/presets'
import { IUniverInstanceService } from '@univerjs/presets'
import JSZip from 'jszip'
import { afterEach, describe, expect, it } from 'vitest'
import { rewriteForEngine } from '../../src/functions/rewrite'
import { setLinkBooks } from '../../src/links/function'
import { LINKS_RESOURCE, type LinksState } from '../../src/links/model'
import { changeSource, fileToIndexForm, findExternalReferences, indexToFileForm, rewriteExternalReferences } from '../../src/links/refs'
import { LinksService, type SourceBook } from '../../src/links/service'
import { LinksStore } from '../../src/links/store'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { exportWorkbook, importBytes, readParts } from '../io/helpers'

describe('external references in formula text', () => {
  it('finds every form Excel writes, outside strings and structured references', () => {
    const refs = findExternalReferences("=[Book2.xlsx]Sheet1!$A$1+SUM('[My Book.xlsx]Sheet 1'!A1:B3)+'C:\\Data\\[B.xlsx]S'!C:C+[1]Rates!A1+[Book2.xlsx]!Total&\"[X.xlsx]S!A1\"+T[[#This Row],[Col]]")
    expect(refs.map((r) => [r.file, r.sheet, r.ref, r.folder])).toEqual([
      ['Book2.xlsx', 'Sheet1', '$A$1', ''],
      ['My Book.xlsx', 'Sheet 1', 'A1:B3', ''],
      ['B.xlsx', 'S', 'C:C', 'C:\\Data\\'],
      ['1', 'Rates', 'A1', ''],
      ['Book2.xlsx', '', 'Total', ''],
    ])
  })

  it('rewrites references for the engine and between file and index forms', () => {
    expect(rewriteExternalReferences("=SUM('[My Book.xlsx]Sheet 1'!$A$1:B3)*2")).toBe('=SUM(__XLINK("My Book.xlsx","Sheet 1","A1:B3"))*2')
    expect(rewriteForEngine('=[Book2.xlsx]Sheet1!A1+1')).toBe('=__XLINK("Book2.xlsx","Sheet1","A1")+1')
    expect(indexToFileForm("=[1]Sheet1!A1+'[2]Sheet 2'!B2", (n) => ['', 'Book2.xlsx', 'My Book.xlsx'][n])).toBe("=[Book2.xlsx]Sheet1!A1+'[My Book.xlsx]Sheet 2'!B2")
    const order: string[] = []
    const indexOf = (ref: { file: string }) => (order.includes(ref.file) ? order.indexOf(ref.file) : order.push(ref.file) - 1) + 1
    expect(fileToIndexForm("=[Book2.xlsx]Sheet1!A1+'[My Book.xlsx]Sheet 2'!B2+[book2.xlsx]Sheet1!A2", (ref) => indexOf({ file: ref.file.toLowerCase() }))).toBe("=[1]Sheet1!A1+'[2]Sheet 2'!B2+[1]Sheet1!A2")
    expect(changeSource('=[Old.xlsx]S!A1*2', 'old.xlsx', 'New Book.xlsx')).toBe("='[New Book.xlsx]S'!A1*2")
  })
})

/** An .xlsx whose formulas refer to Prices.xlsx through Excel's own external link part, written by hand. */
async function linkedFixture(): Promise<Uint8Array> {
  const base = await exportWorkbook({
    sheetOrder: ['s'],
    sheets: { s: { id: 's', name: 'Model', rowCount: 20, columnCount: 5, cellData: { 0: { 0: { v: 'qty' }, 1: { v: 3 } }, 1: { 0: { f: '=B1*2', v: 6 } }, 2: { 0: { f: '=B1*3', v: 9 } } } } },
  } as unknown as Partial<IWorkbookData>)
  const zip = await JSZip.loadAsync(base)
  let sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
  sheet = sheet.replace('<f>B1*2</f><v>6</v>', '<f>[1]Prices!$B$2*B1</f><v>30</v>').replace('<f>B1*3</f><v>9</v>', "<f>SUM('[1]Price list'!A1:A3)</f><v>60</v>")
  zip.file('xl/worksheets/sheet1.xml', sheet)
  zip.file('xl/externalLinks/externalLink1.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><externalBook r:id="rId1"><sheetNames><sheetName val="Prices"/><sheetName val="Price list"/></sheetNames><definedNames><definedName name="Rate" refersTo="=Prices!$B$3"/></definedNames><sheetDataSet><sheetData sheetId="0"><row r="2"><cell r="B2"><v>10</v></cell></row><row r="3"><cell r="B3"><v>0.5</v></cell></row></sheetData><sheetData sheetId="1"><row r="1"><cell r="A1"><v>10</v></cell></row><row r="2"><cell r="A2" t="str"><v>n/a</v></cell></row><row r="3"><cell r="A3"><v>50</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>')
  zip.file('xl/externalLinks/_rels/externalLink1.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath" Target="Prices.xlsx" TargetMode="External"/></Relationships>')
  let rels = await zip.file('xl/_rels/workbook.xml.rels')!.async('string')
  rels = rels.replace('</Relationships>', '<Relationship Id="rIdX1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink" Target="externalLinks/externalLink1.xml"/></Relationships>')
  zip.file('xl/_rels/workbook.xml.rels', rels)
  let workbook = await zip.file('xl/workbook.xml')!.async('string')
  workbook = workbook.replace('</sheets>', '</sheets><externalReferences><externalReference r:id="rIdX1"/></externalReferences>')
  if (!workbook.includes('xmlns:r=')) workbook = workbook.replace('<workbook ', '<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ')
  zip.file('xl/workbook.xml', workbook)
  let types = await zip.file('[Content_Types].xml')!.async('string')
  types = types.replace('</Types>', '<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>')
  zip.file('[Content_Types].xml', types)
  return new Uint8Array(await zip.generateAsync({ type: 'uint8array' }))
}

describe('links to other workbooks', () => {
  let engine: HeadlessEngine | null = null
  afterEach(() => {
    engine?.dispose()
    engine = null
    setLinkBooks([])
  })

  /** The imported workbook open in the real engine, with the store and service the app installs. */
  async function open(workbook: Partial<IWorkbookData>) {
    const state = JSON.parse(workbook.resources!.find((r) => r.name === LINKS_RESOURCE)!.data) as LinksState
    // In the app the resource loads (and reaches the worker) before the first calculation.
    setLinkBooks(state.books)
    engine = createHeadlessEngine({ workbook: { ...workbook, id: 'book', rowCount: 100 } as Partial<IWorkbookData> })
    const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
    injector.get(IUniverInstanceService).focusUnit('book')
    const store = new LinksStore(injector)
    // As src/links/index.ts does: the cache follows the store, then everything recalculates.
    store.subscribe(() => setLinkBooks(store.all().flatMap((s) => s.books)))
    store.set('book', state, { undoable: false })
    const recalc = async () => {
      engine!.univerAPI.getFormula().executeCalculation()
      await engine!.univerAPI.getFormula().onCalculationResultApplied(5000)
    }
    await recalc()
    return { store, service: new LinksService(engine.univerAPI, store), recalc, engine }
  }

  it('imports Excel\'s link part: file names in formulas, cached values, names', async () => {
    const book = await importBytes('model.xlsx', await linkedFixture())
    const sheet = book.sheet('Model')
    expect(sheet.cellData![1][0]).toMatchObject({ f: '=[Prices.xlsx]Prices!$B$2*B1', v: 30 })
    expect(sheet.cellData![2][0]).toMatchObject({ f: "=SUM('[Prices.xlsx]Price list'!A1:A3)", v: 60 })
    const state = book.resource<LinksState>(LINKS_RESOURCE)!
    expect(state.books).toEqual([{
      id: 'link-1', file: 'Prices.xlsx', target: 'Prices.xlsx', status: 'cached',
      sheets: [{ name: 'Prices', cells: { B2: 10, B3: 0.5 } }, { name: 'Price list', cells: { A1: 10, A2: 'n/a', A3: 50 } }],
      names: [{ name: 'Rate', refersTo: '=Prices!$B$3' }],
    }])
    expect(book.report.items.some((item) => item.part === 'External links' && item.message.includes('calculate from the values Excel saved'))).toBe(true)
  })

  it('calculates from the cache, including ranges inside SUM and names in the other book', async () => {
    const book = await importBytes('model.xlsx', await linkedFixture())
    const { recalc } = await open(book.workbook)
    expect(engine!.get('A2')).toBe(30)
    // SUM skips the text in the cached range, as with the real cells.
    expect(engine!.get('A3')).toBe(60)
    await engine!.set({ C1: '=[Prices.xlsx]!Rate*100', C2: "=[Prices.xlsx]Nope!A1", C3: '=[Other.xlsx]S!A1', C4: '=[Prices.xlsx]Prices!Z99' })
    await recalc()
    expect(engine!.get('C1')).toBe(50)
    expect(engine!.get('C2')).toBe('#REF!')
    expect(engine!.get('C3')).toBe('#REF!')
    // An empty cell of a linked sheet reads as 0, as in Excel.
    expect(engine!.get('C4')).toBe(0)
  })

  it('updates values from the linked workbook, and recalculates', async () => {
    const book = await importBytes('model.xlsx', await linkedFixture())
    const { service, store, recalc } = await open(book.workbook)
    const prices: SourceBook = {
      sheetOrder: ['p', 'l'],
      sheets: {
        p: { name: 'Prices', cellData: { 1: { 1: { v: 12, t: 2 } }, 2: { 1: { v: 0.25, t: 2 } } } },
        l: { name: 'Price list', cellData: { 0: { 0: { v: 1, t: 2 } }, 1: { 0: { v: 2, t: 2 } }, 2: { 0: { v: 3, t: 2 } } } },
      },
    }
    const result = service.update('prices.xlsx', prices)
    expect(result).toMatchObject({ file: 'Prices.xlsx', cells: 4, missingSheets: [] })
    const link = store.get('book').books[0]
    expect(link.status).toBe('updated')
    expect(link.sheets.find((s) => s.name === 'Prices')!.cells).toEqual({ B2: 12 })
    await recalc()
    expect(engine!.get('A2')).toBe(36)
    expect(engine!.get('A3')).toBe(6)
  })

  it('breaks a link in one undoable step', async () => {
    const book = await importBytes('model.xlsx', await linkedFixture())
    const { service, store } = await open(book.workbook)
    const sheet = engine!.univerAPI.getActiveWorkbook()!.getActiveSheet().getSheet()
    expect(service.breakLink('Prices.xlsx')).toBe(2)
    expect(sheet.getCellRaw(1, 0)).toMatchObject({ v: 30 })
    expect(sheet.getCellRaw(1, 0)?.f ?? null).toBeNull()
    expect(store.get('book').books).toEqual([])
    await engine!.univerAPI.undo()
    expect(sheet.getCellRaw(1, 0)?.f).toBe('=[Prices.xlsx]Prices!$B$2*B1')
    expect(sheet.getCellRaw(2, 0)?.f).toBe("=SUM('[Prices.xlsx]Price list'!A1:A3)")
    expect(store.get('book').books.map((b) => b.file)).toEqual(['Prices.xlsx'])
  })

  it('creates a link entry when a formula naming a new file is typed (service)', async () => {
    const book = await importBytes('model.xlsx', await linkedFixture())
    const { service, store } = await open(book.workbook)
    service.ensureEntries(['Budget 2027.xlsx', 'prices.xlsx'])
    expect(store.get('book').books.map((b) => [b.file, b.status])).toEqual([['Prices.xlsx', 'cached'], ['Budget 2027.xlsx', 'missing']])
  })

  it('exports Excel\'s link parts and survives a round trip', async () => {
    const book = await importBytes('model.xlsx', await linkedFixture())
    const bytes = await exportWorkbook(book.workbook)
    const parts = await readParts(bytes)
    const sheetXml = await parts.text('xl/worksheets/sheet1.xml')
    expect(sheetXml).toContain('<f>[1]Prices!$B$2*B1</f>')
    expect(sheetXml).toContain("<f>SUM('[1]Price list'!A1:A3)</f>")
    const link = await parts.text('xl/externalLinks/externalLink1.xml')
    expect(link).toContain('<sheetNames><sheetName val="Prices"/><sheetName val="Price list"/></sheetNames>')
    expect(link).toContain('<definedNames><definedName name="Rate" refersTo="=Prices!$B$3"/></definedNames>')
    expect(link).toContain('<sheetData sheetId="1"><row r="1"><cell r="A1"><v>10</v></cell></row><row r="2"><cell r="A2" t="str"><v>n/a</v></cell></row>')
    const rels = await parts.text('xl/externalLinks/_rels/externalLink1.xml.rels')
    expect(rels).toMatch(/Type="http:\/\/schemas\.openxmlformats\.org\/officeDocument\/2006\/relationships\/externalLinkPath" Target="Prices\.xlsx" TargetMode="External"/)
    expect(await parts.text('xl/workbook.xml')).toMatch(/<\/sheets><externalReferences><externalReference r:id="rId\d+"\/><\/externalReferences>/)
    expect(await parts.text('[Content_Types].xml')).toContain('/xl/externalLinks/externalLink1.xml')
    const again = await importBytes('again.xlsx', bytes)
    expect(again.sheet('Model').cellData![1][0]).toMatchObject({ f: '=[Prices.xlsx]Prices!$B$2*B1', v: 30 })
    expect(again.resource<LinksState>(LINKS_RESOURCE)!.books[0].sheets).toEqual(book.resource<LinksState>(LINKS_RESOURCE)!.books[0].sheets)
  })
})
