import { REL, type XlsxPackage } from './package'
import { attrNS, children, descendants, NS, parseXml, path, serializeXml } from './xml'

/**
 * A copy of the package trimmed to what ExcelJS is used for on import: cells,
 * styles and sheet layout.
 *
 * ExcelJS's reader throws on files it did not expect (absolute relationship
 * targets as openpyxl and others write them, chart drawings, threaded comments,
 * some table and validation markup), which would make the whole file fail to
 * open. Every part it would trip over is read by this app's own part modules
 * anyway, so it is removed from the copy ExcelJS sees.
 */

const SHEET_ELEMENTS_TO_DROP = new Set([
  'drawing', 'legacyDrawing', 'legacyDrawingHF', 'drawingHF', 'picture', 'oleObjects', 'controls', 'tableParts',
  'conditionalFormatting', 'dataValidations', 'hyperlinks', 'extLst', 'autoFilter', 'sortState', 'customSheetViews',
  'sheetProtection', 'protectedRanges', 'scenarios', 'webPublishItems', 'smartTags', 'ignoredErrors', 'cellWatches',
  'rowBreaks', 'colBreaks', 'headerFooter', 'pageSetup', 'printOptions',
])

const WORKBOOK_ELEMENTS_TO_DROP = new Set(['definedNames', 'externalReferences', 'pivotCaches', 'extLst', 'customWorkbookViews', 'webPublishObjects', 'fileRecoveryPr', 'workbookProtection'])
const WORKBOOK_RELS_TO_KEEP = new Set<string>([REL.worksheet, REL.styles, REL.sharedStrings, REL.theme])

export async function packageForExcelJS(pkg: XlsxPackage, workbookPath: string): Promise<Uint8Array> {
  const { default: JSZip } = await import('jszip')
  const out = new JSZip()
  const workbookRels = await pkg.rels(workbookPath)
  const sheetPaths = new Set(workbookRels.filter((rel) => rel.type === REL.worksheet).map((rel) => rel.target))
  const keptTargets = new Set(workbookRels.filter((rel) => WORKBOOK_RELS_TO_KEEP.has(rel.type)).map((rel) => rel.target))

  const relsXml = (owner: string, rels: Array<{ id: string; type: string; target: string }>) => {
    const folder = owner.includes('/') ? owner.slice(0, owner.lastIndexOf('/') + 1) : ''
    const body = rels.map((rel) => {
      // Relative targets: ExcelJS cannot resolve absolute ones.
      const target = rel.target.startsWith(folder) ? rel.target.slice(folder.length) : `/${rel.target}`
      return `<Relationship Id="${rel.id}" Type="${rel.type}" Target="${target}"/>`
    }).join('')
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS.pkgRel}">${body}</Relationships>`
  }

  for (const partPath of pkg.paths()) {
    if (partPath.endsWith('.rels')) continue
    if (sheetPaths.has(partPath)) {
      const doc = parseXml((await pkg.text(partPath)) ?? '')
      if (!doc) continue
      const root = doc.documentElement
      for (const el of children(root)) if (SHEET_ELEMENTS_TO_DROP.has(el.localName)) root.removeChild(el)
      // Data-table formulas ({=TABLE()}) are read by whatif.ts; ExcelJS should see their cached values only.
      for (const f of descendants(root, 'f')) if (f.getAttribute('t') === 'dataTable') f.parentNode?.removeChild(f)
      // Hyperlinks were dropped above; ExcelJS would otherwise look their ids up in the removed relationships.
      out.file(partPath, serializeXml(doc))
      continue
    }
    if (partPath === workbookPath) {
      const doc = parseXml((await pkg.text(partPath)) ?? '')
      if (!doc) continue
      const root = doc.documentElement
      for (const el of children(root)) if (WORKBOOK_ELEMENTS_TO_DROP.has(el.localName)) root.removeChild(el)
      // Chart sheets and dialog sheets are listed in <sheets> but are not worksheets.
      const sheets = path(root, 'sheets')
      for (const sheet of children(sheets, 'sheet')) {
        const rel = workbookRels.find((candidate) => candidate.id === attrNS(sheet, NS.r, 'id'))
        if (!rel || rel.type !== REL.worksheet) sheets?.removeChild(sheet)
      }
      out.file(partPath, serializeXml(doc))
      continue
    }
    if (partPath === '[Content_Types].xml' || keptTargets.has(partPath) || partPath.startsWith('docProps/')) {
      out.file(partPath, (await pkg.bytes(partPath))!)
    }
  }
  out.file('_rels/.rels', relsXml('', (await pkg.rels('')).filter((rel) => rel.type === REL.officeDocument)))
  out.file(`${workbookPath.slice(0, workbookPath.lastIndexOf('/') + 1)}_rels/${workbookPath.slice(workbookPath.lastIndexOf('/') + 1)}.rels`,
    relsXml(workbookPath, workbookRels.filter((rel) => WORKBOOK_RELS_TO_KEEP.has(rel.type) && !rel.external)))
  // The content-type list may still name parts that were left out; ExcelJS ignores those.
  return out.generateAsync({ type: 'uint8array', compression: 'STORE' })
}
